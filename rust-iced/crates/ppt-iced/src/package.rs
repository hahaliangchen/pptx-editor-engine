use anyhow::{Context, Result, ensure};
use iced::widget::image;
use quickagent_iced_sdk::client::strip_verbatim_prefix;
use roxmltree::{Document, Node};
use std::{
    collections::BTreeMap,
    fs::File,
    io::{Cursor, Read},
    path::{Path, PathBuf},
    sync::Arc,
};
use zip::ZipArchive;
mod write;

const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RP: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const PRES: &str = "ppt/presentation.xml";
const MAX_XML: u64 = 12 * 1024 * 1024;
const MAX_PACKAGE: u64 = 160 * 1024 * 1024;
const W: f32 = 12_192_000.;
const H: f32 = 6_858_000.;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Align {
    #[default]
    Left,
    Center,
    Right,
}
impl Align {
    pub const ALL: [Self; 3] = [Self::Left, Self::Center, Self::Right];
    fn read(s: Option<&str>) -> Self {
        match s {
            Some("ctr") => Self::Center,
            Some("r") => Self::Right,
            _ => Self::Left,
        }
    }
    fn xml(self) -> &'static str {
        match self {
            Self::Left => "l",
            Self::Center => "ctr",
            Self::Right => "r",
        }
    }
}
impl std::fmt::Display for Align {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(match self {
            Self::Left => "Left",
            Self::Center => "Center",
            Self::Right => "Right",
        })
    }
}
#[derive(Debug, Clone)]
pub enum Visual {
    Rect,
    Oval,
    Image(image::Handle),
    Unsupported,
}
#[derive(Debug, Clone)]
pub struct Shape {
    pub index: Option<usize>,
    pub name: String,
    pub text: String,
    pub xywh: [f32; 4],
    pub size: f32,
    pub align: Align,
    pub fg: u32,
    pub fill: Option<u32>,
    pub bold: bool,
    pub visual: Visual,
    pub text_box: bool,
    pub title: bool,
    pub bullets: bool,
}
#[derive(Debug, Clone)]
pub struct Slide {
    pub source: Option<usize>,
    pub primary: bool,
    pub shapes: Vec<Shape>,
    pub background: u32,
    pub notes: String,
    pub unsupported: bool,
}
impl Slide {
    pub fn title_index(&self) -> Option<usize> {
        self.shapes.iter().position(|s| s.title).or_else(|| {
            self.shapes
                .iter()
                .position(|s| s.text_box && !s.text.trim().is_empty())
        })
    }
    pub fn title(&self) -> &str {
        self.title_index()
            .and_then(|i| self.shapes[i].text.lines().next())
            .filter(|s| !s.trim().is_empty())
            .unwrap_or("Untitled slide")
    }
}
#[derive(Debug, Clone)]
struct SourceSlide {
    path: String,
    id: String,
    rid: String,
    notes: Option<String>,
    links: Vec<Link>,
}
#[derive(Debug, Clone)]
struct Link {
    id: String,
    kind: String,
    target: String,
    external: bool,
}
impl Link {
    fn is(&self, kind: &str) -> bool {
        self.kind.rsplit('/').next() == Some(kind)
    }
}
#[derive(Debug, Clone)]
struct Source {
    bytes: Arc<[u8]>,
    slides: Vec<SourceSlide>,
    original: Vec<Slide>,
}
#[derive(Debug, Clone)]
pub struct Deck {
    pub slides: Vec<Slide>,
    pub width: f32,
    pub height: f32,
    source: Option<Arc<Source>>,
}
impl Deck {
    pub fn open(path: &Path) -> Result<Self> {
        let f = File::open(path)?;
        ensure!(f.metadata()?.len() <= MAX_PACKAGE, "PPTX exceeds 160 MiB");
        let mut bytes = Vec::new();
        f.take(MAX_PACKAGE + 1).read_to_end(&mut bytes)?;
        ensure!(bytes.len() as u64 <= MAX_PACKAGE, "PPTX exceeds 160 MiB");
        Self::read(bytes.into())
    }
    fn read(bytes: Arc<[u8]>) -> Result<Self> {
        let mut z = ZipArchive::new(Cursor::new(bytes.clone()))
            .context("Not a supported PPTX ZIP package")?;
        ensure!(z.len() <= 20_000, "PPTX contains too many ZIP entries");
        let main = xml(&mut z, PRES)?;
        let doc = Document::parse(&main)?;
        let root = doc.root_element();
        ensure!(
            root.tag_name().name() == "presentation",
            "Invalid presentation part"
        );
        let dims = child(root, "sldSz");
        let width = dims
            .and_then(|n| num(n, "cx"))
            .filter(|v| *v >= 1.)
            .unwrap_or(W);
        let height = dims
            .and_then(|n| num(n, "cy"))
            .filter(|v| *v >= 1.)
            .unwrap_or(H);
        let rel = relationships(&mut z, PRES)?;
        let mut slides = vec![];
        let mut items = vec![];
        let mut images = BTreeMap::<String, image::Handle>::new();
        let mut image_budget = 96 * 1024 * 1024;
        let ids = child(root, "sldIdLst").context("Missing slide list")?;
        for n in ids.children().filter(|n| named(*n, "sldId")) {
            ensure!(slides.len() < 500, "More than 500 slides are not supported");
            let rid = rel_attr(n, "id").context("Missing slide relationship")?;
            let r = rel
                .iter()
                .find(|r| r.id == rid && r.is("slide") && !r.external)
                .context("Slide relationship is not available")?;
            let path = part(PRES, &r.target).context("Invalid slide relationship")?;
            let links = relationships(&mut z, &path)?;
            let data = xml(&mut z, &path)?;
            let doc = Document::parse(&data)?;
            let root = doc.root_element();
            let notes = links
                .iter()
                .find(|r| r.is("notesSlide") && !r.external)
                .and_then(|r| part(&path, &r.target));
            let note = notes
                .as_ref()
                .and_then(|p| xml(&mut z, p).ok())
                .and_then(|s| {
                    Document::parse(&s)
                        .ok()
                        .and_then(|d| notes_body(d.root_element()).map(text_of))
                })
                .unwrap_or_default();
            let layout = links
                .iter()
                .find(|r| r.is("slideLayout") && !r.external)
                .and_then(|r| part(&path, &r.target))
                .and_then(|p| xml(&mut z, &p).ok());
            let layout = layout.as_ref().and_then(|s| Document::parse(s).ok());
            let mut slide = Slide {
                source: Some(slides.len()),
                primary: true,
                shapes: vec![],
                background: 0xffffff,
                notes: note,
                unsupported: false,
            };
            if let Some(bg) = child(root, "cSld")
                .and_then(|c| child(c, "bg"))
                .and_then(|b| child(b, "bgPr"))
                .and_then(solid)
            {
                slide.background = bg;
            }
            if descendant(root, "timing").is_some() || descendant(root, "transition").is_some() {
                slide.unsupported = true;
            }
            if let Some(shapes) = tree(root) {
                for (i, node) in shapes.children().filter(Node::is_element).enumerate() {
                    let tag = node.tag_name().name();
                    if matches!(tag, "nvGrpSpPr" | "grpSpPr" | "extLst") {
                        continue;
                    }
                    let body = child(node, "txBody");
                    let txt = body.map(text_of).unwrap_or_default();
                    let placeholder = descendant(node, "ph");
                    let title = placeholder
                        .and_then(|p| p.attribute("type"))
                        .is_some_and(|t| matches!(t, "title" | "ctrTitle"));
                    let inherited = placeholder.and_then(|ph| {
                        layout
                            .as_ref()
                            .and_then(|d| tree(d.root_element()))
                            .and_then(|t| {
                                t.children().find(|q| {
                                    descendant(*q, "ph").is_some_and(|p| placeholder_matches(p, ph))
                                })
                            })
                    });
                    let props = child(node, "spPr");
                    let xf = props
                        .and_then(|s| child(s, "xfrm"))
                        .or_else(|| child(node, "xfrm"))
                        .or_else(|| {
                            inherited
                                .and_then(|n| child(n, "spPr"))
                                .and_then(|n| child(n, "xfrm"))
                        });
                    let xywh = xf
                        .and_then(|n| geometry(n, width, height))
                        .unwrap_or(if title {
                            [0.07, 0.075, 0.86, 0.18]
                        } else {
                            [0.10, 0.27, 0.80, 0.56]
                        });
                    let rpr = body.and_then(|b| descendant(b, "rPr"));
                    let ppr = body.and_then(|b| descendant(b, "pPr"));
                    let size = rpr
                        .and_then(|n| num(n, "sz"))
                        .map(|s| s / 100.)
                        .filter(|s| (1. ..=400.).contains(s))
                        .unwrap_or(if title { 36. } else { 22. });
                    let fg = rpr
                        .and_then(solid)
                        .unwrap_or(if slide.background < 0x555555 {
                            0xffffff
                        } else {
                            0x182331
                        });
                    let fill = props.and_then(solid);
                    let geom = props
                        .and_then(|p| child(p, "prstGeom"))
                        .and_then(|n| n.attribute("prst"));
                    let visual = match tag {
                        "sp" if geom == Some("ellipse") => Visual::Oval,
                        "sp" if geom.is_none_or(|v| matches!(v, "rect" | "roundRect"))
                            && !props.is_some_and(|p| child(p, "custGeom").is_some()) =>
                        {
                            Visual::Rect
                        }
                        "pic" => {
                            let name = descendant(node, "blip")
                                .and_then(|n| rel_attr(n, "embed"))
                                .and_then(|id| links.iter().find(|r| r.id == id && !r.external))
                                .and_then(|r| part(&path, &r.target));
                            name.and_then(|p| {
                                if let Some(h) = images.get(&p) {
                                    return Some(h.clone());
                                }
                                let suffix = p.rsplit('.').next()?.to_ascii_lowercase();
                                if !matches!(
                                    suffix.as_str(),
                                    "png" | "jpg" | "jpeg" | "webp" | "gif" | "bmp"
                                ) {
                                    return None;
                                }
                                let data =
                                    read_part(&mut z, &p, image_budget.min(16 * 1024 * 1024))
                                        .ok()?;
                                image_budget -= data.len() as u64;
                                let h = image::Handle::from_bytes(data);
                                images.insert(p, h.clone());
                                Some(h)
                            })
                            .map_or(Visual::Unsupported, Visual::Image)
                        }
                        _ => Visual::Unsupported,
                    };
                    slide.unsupported |= matches!(visual, Visual::Unsupported)
                        || xf.is_some_and(|n| {
                            ["rot", "flipH", "flipV"]
                                .iter()
                                .any(|a| n.attribute(*a).is_some())
                        });
                    let name = descendant(node, "cNvPr")
                        .and_then(|n| n.attribute("name"))
                        .unwrap_or(tag)
                        .to_owned();
                    slide.shapes.push(Shape {
                        index: Some(i),
                        name,
                        text: txt,
                        xywh,
                        size,
                        align: Align::read(ppr.and_then(|n| n.attribute("algn"))),
                        fg,
                        fill,
                        bold: rpr.is_some_and(|r| r.attribute("b") == Some("1")) || title,
                        visual,
                        text_box: body.is_some() && tag == "sp",
                        title,
                        bullets: ppr.is_some_and(|r| {
                            child(r, "buChar").is_some() || child(r, "buAutoNum").is_some()
                        }),
                    });
                }
            }
            slides.push(slide);
            items.push(SourceSlide {
                path,
                id: n.attribute("id").unwrap_or("256").to_owned(),
                rid: rid.to_owned(),
                notes,
                links,
            });
        }
        ensure!(!slides.is_empty(), "The presentation has no slides");
        Ok(Self {
            width,
            height,
            source: Some(Arc::new(Source {
                bytes,
                slides: items,
                original: slides.clone(),
            })),
            slides,
        })
    }
    pub fn export(&self, path: &Path, replace: bool) -> Result<()> {
        write::export(self, path, replace)
    }
    pub fn blank() -> Slide {
        Slide {
            source: None,
            primary: false,
            shapes: vec![
                shape(
                    "Title",
                    "New slide",
                    [0.07, 0.08, 0.86, 0.18],
                    39.,
                    0x153547,
                    None,
                    true,
                    true,
                ),
                shape(
                    "Text box",
                    "",
                    [0.07, 0.31, 0.86, 0.52],
                    24.,
                    0x304455,
                    None,
                    false,
                    false,
                ),
            ],
            background: 0xffffff,
            notes: String::new(),
            unsupported: false,
        }
    }
    pub fn demo() -> Self {
        let titles = [
            "The next quarter",
            "Three operating priorities",
            "Milestones & decisions",
            "From plan to execution",
        ];
        let subtitles = [
            "Operating plan  /  Product & Growth",
            "Focus resources where the results compound",
            "Four checkpoints for a measurable quarter",
            "Owners, measures and the next conversation",
        ];
        let mut slides = vec![];
        for i in 0..titles.len() {
            let mut shapes = vec![
                shape(
                    "Kicker",
                    "FIELDNOTES   /   FY26  Q3",
                    [0.073, 0.091, 0.70, 0.043],
                    14.,
                    0x087164,
                    None,
                    true,
                    false,
                ),
                shape(
                    "Title",
                    titles[i],
                    [0.07, 0.188, 0.86, 0.148],
                    52.,
                    0x172f47,
                    None,
                    true,
                    true,
                ),
                shape(
                    "Subtitle",
                    subtitles[i],
                    [0.073, 0.348, 0.83, 0.09],
                    23.,
                    0x415967,
                    None,
                    false,
                    false,
                ),
            ];
            let cards = match i {
                0 => [
                    ("01", "Build", "Ship the core workflow"),
                    ("02", "Measure", "Tighten the reporting loop"),
                    ("03", "Scale", "Expand what works"),
                ],
                1 => [
                    ("01", "Retention", "Make activation stick"),
                    ("02", "Reliability", "Raise the quality floor"),
                    ("03", "Pipeline", "Convert qualified demand"),
                ],
                2 => [
                    ("JUL", "Baseline", "Agree on scorecards"),
                    ("AUG", "Pilot", "Read out field data"),
                    ("SEP", "Decide", "Fund the next phase"),
                ],
                _ => [
                    ("01", "Owners", "Publish responsibilities"),
                    ("02", "Reviews", "Meet every two weeks"),
                    ("03", "Actions", "Track open decisions"),
                ],
            };
            for (j, (n, h, d)) in cards.into_iter().enumerate() {
                let x = 0.073 + j as f32 * 0.291;
                shapes.push(shape(
                    "Card",
                    "",
                    [x, 0.54, 0.266, 0.263],
                    19.,
                    0x16344b,
                    Some([0xe0f2ec, 0xe6eef8, 0xf5ede0][j]),
                    false,
                    false,
                ));
                shapes.push(shape(
                    "Index",
                    n,
                    [x + 0.022, 0.567, 0.22, 0.05],
                    14.,
                    0x23575c,
                    None,
                    true,
                    false,
                ));
                shapes.push(shape(
                    "Heading",
                    h,
                    [x + 0.022, 0.634, 0.23, 0.069],
                    25.,
                    0x172f47,
                    None,
                    true,
                    false,
                ));
                shapes.push(shape(
                    "Caption",
                    d,
                    [x + 0.022, 0.725, 0.232, 0.055],
                    13.,
                    0x344d5b,
                    None,
                    false,
                    false,
                ));
            }
            shapes.push(shape(
                "Footer",
                "OPERATING PLAN  /  INTERNAL",
                [0.073, 0.895, 0.63, 0.043],
                13.,
                0x4a646a,
                None,
                true,
                false,
            ));
            shapes.push(shape(
                "Page",
                &format!("{:02}", i + 1),
                [0.879, 0.895, 0.08, 0.05],
                15.,
                0x087164,
                None,
                true,
                false,
            ));
            let notes = [
                "Open with the quarter’s operating thesis. Reference the three workstreams before discussing individual commitments.",
                "Ask each lead to confirm the constraint that limits their priority.",
                "Call out the decision dates and reserve time for dependencies.",
                "Close by confirming the owners of the next review.",
            ];
            slides.push(Slide {
                source: None,
                primary: false,
                shapes,
                background: 0xf8fcfa,
                notes: notes[i].into(),
                unsupported: false,
            });
        }
        Self {
            slides,
            width: W,
            height: H,
            source: None,
        }
    }
}
#[allow(clippy::too_many_arguments)]
fn shape(
    name: &str,
    text: &str,
    xywh: [f32; 4],
    size: f32,
    fg: u32,
    fill: Option<u32>,
    bold: bool,
    title: bool,
) -> Shape {
    Shape {
        index: None,
        name: name.into(),
        text: text.into(),
        xywh,
        size,
        align: Align::Left,
        fg,
        fill,
        bold,
        visual: Visual::Rect,
        text_box: !text.is_empty() || name == "Text box",
        title,
        bullets: false,
    }
}
fn named(n: Node<'_, '_>, name: &str) -> bool {
    n.is_element() && n.tag_name().name() == name
}
fn child<'a, 'd>(n: Node<'a, 'd>, name: &str) -> Option<Node<'a, 'd>> {
    n.children().find(|n| named(*n, name))
}
fn descendant<'a, 'd>(n: Node<'a, 'd>, name: &str) -> Option<Node<'a, 'd>> {
    n.descendants().find(|n| named(*n, name))
}
fn tree<'a, 'd>(n: Node<'a, 'd>) -> Option<Node<'a, 'd>> {
    child(child(n, "cSld")?, "spTree")
}
fn notes_body<'a, 'd>(n: Node<'a, 'd>) -> Option<Node<'a, 'd>> {
    tree(n)?
        .children()
        .find(|q| descendant(*q, "ph").is_some_and(|p| p.attribute("type") == Some("body")))
        .and_then(|n| child(n, "txBody"))
}
fn text_of(n: Node<'_, '_>) -> String {
    n.children()
        .filter(|p| named(*p, "p"))
        .map(|p| {
            p.children()
                .filter_map(|r| {
                    if named(r, "br") {
                        Some("\n")
                    } else {
                        child(r, "t").and_then(|n| n.text())
                    }
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}
fn num(n: Node<'_, '_>, key: &str) -> Option<f32> {
    n.attribute(key)?
        .parse::<f32>()
        .ok()
        .filter(|v| v.is_finite())
}
fn geometry(n: Node<'_, '_>, w: f32, h: f32) -> Option<[f32; 4]> {
    let o = child(n, "off")?;
    let e = child(n, "ext")?;
    Some([
        num(o, "x")? / w,
        num(o, "y")? / h,
        num(e, "cx")? / w,
        num(e, "cy")? / h,
    ])
}
fn placeholder_matches(p: Node<'_, '_>, q: Node<'_, '_>) -> bool {
    p.attribute("idx").unwrap_or("0") == q.attribute("idx").unwrap_or("0")
        && p.attribute("type").unwrap_or("obj") == q.attribute("type").unwrap_or("obj")
}
fn solid(n: Node<'_, '_>) -> Option<u32> {
    let f = child(n, "solidFill")?;
    let color = child(f, "srgbClr")?;
    u32::from_str_radix(color.attribute("val")?, 16)
        .ok()
        .filter(|v| *v <= 0xffffff)
}
fn rel_attr<'a>(node: Node<'a, '_>, key: &str) -> Option<&'a str> {
    node.attributes()
        .find(|a| {
            a.name() == key
                && a.namespace()
                    .is_some_and(|ns| ns.ends_with("/relationships"))
        })
        .map(|a| a.value())
}
fn rel_name(owner: &str) -> String {
    let (dir, name) = owner.rsplit_once('/').unwrap_or(("", owner));
    if dir.is_empty() {
        format!("_rels/{name}.rels")
    } else {
        format!("{dir}/_rels/{name}.rels")
    }
}
fn part(owner: &str, target: &str) -> Option<String> {
    if target.contains(['\\', '\0', '?', '#']) || target.starts_with("//") {
        return None;
    }
    let target = urlencoding::decode(target).ok()?;
    if target.contains(['\\', '\0', ':', '?', '#']) {
        return None;
    }
    let mut out: Vec<&str> = if target.starts_with('/') {
        vec![]
    } else {
        owner
            .rsplit_once('/')
            .map_or_else(Vec::new, |(dir, _)| dir.split('/').collect())
    };
    for s in target.split('/') {
        match s {
            "" | "." => {}
            ".." => {
                out.pop()?;
            }
            _ => out.push(s),
        }
    }
    (!out.is_empty()).then(|| out.join("/"))
}
fn relationships(z: &mut ZipArchive<Cursor<Arc<[u8]>>>, owner: &str) -> Result<Vec<Link>> {
    let name = rel_name(owner);
    if z.index_for_name(&name).is_none() {
        return Ok(vec![]);
    }
    let doc = xml(z, &name)?;
    let doc = Document::parse(&doc)?;
    Ok(doc
        .root_element()
        .children()
        .filter(|n| named(*n, "Relationship"))
        .filter_map(|n| {
            Some(Link {
                id: n.attribute("Id")?.into(),
                kind: n.attribute("Type")?.into(),
                target: n.attribute("Target")?.into(),
                external: n.attribute("TargetMode") == Some("External"),
            })
        })
        .collect())
}
fn read_part(z: &mut ZipArchive<Cursor<Arc<[u8]>>>, name: &str, limit: u64) -> Result<Vec<u8>> {
    let f = z
        .by_name(name)
        .with_context(|| format!("Missing part {name}"))?;
    ensure!(f.size() <= limit, "Part exceeds reading limit: {name}");
    let mut data = Vec::new();
    f.take(limit + 1).read_to_end(&mut data)?;
    ensure!(
        data.len() as u64 <= limit,
        "Part exceeds reading limit: {name}"
    );
    Ok(data)
}
fn xml(z: &mut ZipArchive<Cursor<Arc<[u8]>>>, name: &str) -> Result<String> {
    Ok(String::from_utf8(read_part(z, name, MAX_XML)?)?)
}
pub fn local_path(root: &Path, s: &str) -> Result<PathBuf> {
    let raw = s.trim();
    let decoded = if let Some(rest) = raw.strip_prefix("file://") {
        let s = urlencoding::decode(rest)?.into_owned();
        if s.starts_with('/') {
            #[cfg(windows)]
            if s.as_bytes().get(2) == Some(&b':') {
                return local_path(root, &s[1..]);
            }
            s
        } else {
            format!("//{s}")
        }
    } else {
        raw.to_owned()
    };
    let path = strip_verbatim_prefix(Path::new(&decoded));
    let path = PathBuf::from(path.to_string_lossy().replace('\\', "/"));
    ensure!(
        path.extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("pptx")),
        "Choose a .pptx file"
    );
    Ok(if path.is_absolute() {
        path
    } else {
        root.join(path)
    })
}
