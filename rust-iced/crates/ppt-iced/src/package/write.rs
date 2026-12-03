use super::*;
use anyhow::bail;
use std::{io::Write, ops::Range};
use zip::{ZipWriter, write::SimpleFileOptions};

const NOTES_MASTER: &str = "ppt/notesMasters/quickagentNotesMaster.xml";
const SEED_LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const MIME: &str = "application/vnd.openxmlformats-officedocument.presentationml";

type Patches = Vec<(Range<usize>, String)>;
fn patch(s: &str, mut edits: Patches) -> String {
    let mut out = s.to_owned();
    edits.sort_by_key(|(r, _)| r.start);
    for (r, v) in edits.into_iter().rev() {
        out.replace_range(r, &v);
    }
    out
}
fn esc(s: &str) -> String {
    let mut out = String::new();
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            c if c < ' ' && !matches!(c, '\n' | '\t' | '\r')
                || matches!(c, '\u{fffe}' | '\u{ffff}') => {}
            c => out.push(c),
        }
    }
    out
}
fn inside(xml: &str, node: Node<'_, '_>) -> Option<Range<usize>> {
    let r = node.range();
    let tag = &xml[r.clone()];
    let local = r.start + tag.find('>')? + 1;
    let close = r.start + tag.rfind("</")?;
    (local <= close).then_some(local..close)
}
fn opening_end(xml: &str, node: Node<'_, '_>) -> Option<usize> {
    let r = node.range();
    let tag = &xml[r.clone()];
    let mut quote = None;
    for (i, c) in tag.char_indices() {
        match (c, quote) {
            (c, Some(q)) if c == q => quote = None,
            ('\'' | '"', None) => quote = Some(c),
            ('>', None) => return Some(r.start + i),
            _ => {}
        }
    }
    None
}
fn attr_edit(
    xml: &str,
    node: Node<'_, '_>,
    name: &str,
    value: &str,
) -> Option<(Range<usize>, String)> {
    if let Some(a) = node
        .attributes()
        .find(|a| a.name() == name && a.namespace().is_none())
    {
        Some((a.range_value(), esc(value)))
    } else {
        let end = opening_end(xml, node)?;
        let at = end - usize::from(xml.as_bytes().get(end - 1) == Some(&b'/'));
        Some((at..at, format!(" {name}=\"{}\"", esc(value))))
    }
}
fn link(id: &str, kind: &str, target: &str) -> Link {
    Link {
        id: id.into(),
        kind: format!("{R}/{kind}"),
        target: target.into(),
        external: false,
    }
}
fn rel_xml(links: &[Link]) -> String {
    let mut out = format!("<Relationships xmlns=\"{RP}\">");
    for r in links {
        let mode = if r.external {
            " TargetMode=\"External\""
        } else {
            ""
        };
        out.push_str(&format!(
            "<Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\"{mode}/>",
            esc(&r.id),
            esc(&r.kind),
            esc(&r.target)
        ));
    }
    out.push_str("</Relationships>");
    out
}
fn rel_id(links: &[Link]) -> String {
    (1..)
        .map(|i| format!("rIdQuickAgent{i}"))
        .find(|s| !links.iter().any(|r| &r.id == s))
        .expect("unused relationship ID")
}
fn target(path: &str) -> String {
    format!(
        "/{}",
        path.split('/')
            .map(|s| urlencoding::encode(s).into_owned())
            .collect::<Vec<_>>()
            .join("/")
    )
}
fn new_part(
    z: &Option<ZipArchive<Cursor<Arc<[u8]>>>>,
    parts: &BTreeMap<String, String>,
    dir: &str,
    kind: &str,
) -> String {
    (1..)
        .map(|i| format!("{dir}/quickagent{kind}{i}.xml"))
        .find(|p| {
            !parts.contains_key(p) && z.as_ref().is_none_or(|z| z.index_for_name(p).is_none())
        })
        .expect("unused part name")
}
fn point(v: f32, scale: f32) -> i64 {
    (v * scale).round().clamp(-272730423., 272730423.) as i64
}
fn position([x, y, w, h]: [f32; 4], deck: &Deck) -> [i64; 4] {
    [
        point(x, deck.width),
        point(y, deck.height),
        point(w, deck.width).max(1),
        point(h, deck.height).max(1),
    ]
}
fn xfrm(shape: &Shape, deck: &Deck) -> String {
    let [x, y, w, h] = position(shape.xywh, deck);
    format!(
        "<a:xfrm xmlns:a=\"{A}\"><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm>"
    )
}
fn tx_inner(text: &str, size: f32, align: Align, fg: u32, bold: bool, bullets: bool) -> String {
    let (sz, al, b) = ((size * 100.).round() as u32, align.xml(), u8::from(bold));
    let bullet = if bullets {
        "<a:buChar char=\"•\"/>"
    } else {
        ""
    };
    text.split('\n').map(|line|format!("<a:p xmlns:a=\"{A}\"><a:pPr algn=\"{al}\">{bullet}</a:pPr><a:r><a:rPr sz=\"{sz}\" b=\"{b}\"><a:solidFill><a:srgbClr val=\"{fg:06X}\"/></a:solidFill></a:rPr><a:t xml:space=\"preserve\">{}</a:t></a:r></a:p>",esc(line))).collect()
}
fn patch_text(xml: &str, body: Node<'_, '_>, now: &Shape, old: &Shape, edits: &mut Patches) {
    let pars: Vec<_> = body.children().filter(|n| named(*n, "p")).collect();
    let lines: Vec<_> = now.text.split('\n').collect();
    let text_changed = now.text != old.text;
    if text_changed
        && (lines.len() != pars.len()
            || pars.iter().any(|p| {
                !p.children().any(|r| child(r, "t").is_some())
                    || p.children().any(|r| named(r, "br") || named(r, "fld"))
            }))
    {
        if let (Some(first), Some(last)) = (pars.first(), pars.last()) {
            edits.push((
                first.range().start..last.range().end,
                tx_inner(
                    &now.text,
                    now.size,
                    now.align,
                    now.fg,
                    now.bold,
                    now.bullets,
                ),
            ));
        } else if let Some(r) = inside(xml, body) {
            edits.push((
                r.end..r.end,
                tx_inner(
                    &now.text,
                    now.size,
                    now.align,
                    now.fg,
                    now.bold,
                    now.bullets,
                ),
            ));
        }
        return;
    }
    for (i, p) in pars.into_iter().enumerate() {
        if now.align != old.align {
            if let Some(props) = child(p, "pPr") {
                edits.extend(attr_edit(xml, props, "algn", now.align.xml()));
            } else if let Some(r) = inside(xml, p) {
                edits.push((
                    r.start..r.start,
                    format!("<a:pPr xmlns:a=\"{A}\" algn=\"{}\"/>", now.align.xml()),
                ));
            }
        }
        let mut first = true;
        for run in p.children().filter(|n| named(*n, "r") || named(*n, "fld")) {
            if let Some(t) = child(run, "t") {
                if text_changed {
                    let text = if first { lines[i] } else { "" };
                    if let Some(r) = inside(xml, t) {
                        edits.push((r, esc(text)));
                    } else {
                        edits.push((
                            t.range(),
                            format!(
                                "<a:t xmlns:a=\"{A}\" xml:space=\"preserve\">{}</a:t>",
                                esc(text)
                            ),
                        ));
                    }
                    first = false;
                }
                if now.size != old.size {
                    let sz = ((now.size * 100.).round() as u32).to_string();
                    if let Some(props) = child(run, "rPr") {
                        edits.extend(attr_edit(xml, props, "sz", &sz));
                    } else if let Some(r) = inside(xml, run) {
                        edits.push((
                            r.start..r.start,
                            format!("<a:rPr xmlns:a=\"{A}\" sz=\"{sz}\"/>"),
                        ));
                    }
                }
            }
        }
    }
}
fn edit_slide(xml: &str, now: &Slide, old: &Slide, deck: &Deck) -> Result<String> {
    let doc = Document::parse(xml)?;
    let Some(tree) = tree(doc.root_element()) else {
        return Ok(xml.into());
    };
    let nodes: Vec<_> = tree.children().filter(Node::is_element).collect();
    let mut edits = vec![];
    for (shape, orig) in now.shapes.iter().zip(&old.shapes) {
        let Some(n) = shape.index.and_then(|i| nodes.get(i).copied()) else {
            continue;
        };
        if shape.text_box
            && let Some(body) = child(n, "txBody")
        {
            patch_text(xml, body, shape, orig, &mut edits);
        }
        if shape.xywh != orig.xywh
            && let Some(props) = child(n, "spPr")
        {
            let [x, y, w, h] = position(shape.xywh, deck);
            if let Some(xf) = child(props, "xfrm")
                .filter(|n| child(*n, "off").is_some() && child(*n, "ext").is_some())
            {
                for (sub, a, b, v1, v2) in [("off", "x", "y", x, y), ("ext", "cx", "cy", w, h)] {
                    let sub = child(xf, sub).unwrap();
                    edits.extend(attr_edit(xml, sub, a, &v1.to_string()));
                    edits.extend(attr_edit(xml, sub, b, &v2.to_string()));
                }
            } else if let Some(xf) = child(props, "xfrm") {
                edits.push((xf.range(), xfrm(shape, deck)));
            } else if let Some(r) = inside(xml, props) {
                edits.push((r.start..r.start, xfrm(shape, deck)));
            } else {
                edits.push((
                    props.range(),
                    format!("<p:spPr xmlns:p=\"{P}\">{}</p:spPr>", xfrm(shape, deck)),
                ));
            }
        }
    }
    Ok(patch(xml, edits))
}
fn group() -> &'static str {
    "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
}
fn default_mapping() -> &'static str {
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
}
fn slide_xml(slide: &Slide, deck: &Deck) -> String {
    let mut out = format!(
        "<p:sld xmlns:p=\"{P}\" xmlns:a=\"{A}\" showMasterSp=\"0\"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"{:06X}\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{}",
        slide.background,
        group()
    );
    for (i, s) in slide.shapes.iter().enumerate() {
        let ph = if s.title {
            "<p:ph type=\"title\"/>"
        } else {
            ""
        };
        let fill = s.fill.map_or_else(
            || "<a:noFill/>".into(),
            |c| format!("<a:solidFill><a:srgbClr val=\"{c:06X}\"/></a:solidFill>"),
        );
        let geom = if matches!(s.visual, Visual::Oval) {
            "ellipse"
        } else {
            "rect"
        };
        out.push_str(&format!("<p:sp><p:nvSpPr><p:cNvPr id=\"{}\" name=\"{}\"/><p:cNvSpPr txBox=\"{}\"/><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr>{}<a:prstGeom prst=\"{geom}\"><a:avLst/></a:prstGeom>{fill}<a:ln><a:noFill/></a:ln></p:spPr>",i+2,esc(&s.name),u8::from(s.text_box),xfrm(s,deck)));
        if s.text_box {
            out.push_str(&format!("<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>{}</p:txBody>",tx_inner(&s.text,s.size,s.align,s.fg,s.bold,s.bullets)));
        }
        out.push_str("</p:sp>");
    }
    out.push_str(&format!(
        "</p:spTree></p:cSld>{}</p:sld>",
        default_mapping()
    ));
    out
}
fn notes_shape(s: &str) -> String {
    format!(
        "<p:sp xmlns:p=\"{P}\" xmlns:a=\"{A}\"><p:nvSpPr><p:cNvPr id=\"2000000000\" name=\"Notes Body\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{}</p:txBody></p:sp>",
        tx_inner(s, 12., Align::Left, 0x222222, false, false)
    )
}
fn notes_xml(s: &str) -> String {
    format!(
        "<p:notes xmlns:p=\"{P}\" xmlns:a=\"{A}\"><p:cSld><p:spTree>{}{}</p:spTree></p:cSld>{}</p:notes>",
        group(),
        notes_shape(s),
        default_mapping()
    )
}
fn edit_notes(xml: &str, s: &str) -> Result<String> {
    let doc = Document::parse(xml)?;
    let root = doc.root_element();
    if let Some(body) = notes_body(root) {
        let orig = text_of(body);
        let mut old = shape("Notes", &orig, [0.; 4], 12., 0x222222, None, false, false);
        old.bullets = descendant(body, "buChar").is_some();
        let mut now = old.clone();
        now.text = s.into();
        let mut edits = vec![];
        patch_text(xml, body, &now, &old, &mut edits);
        return Ok(patch(xml, edits));
    }
    let r = tree(root)
        .and_then(|t| inside(xml, t))
        .context("Missing notes shape tree")?;
    Ok(patch(xml, vec![(r.end..r.end, notes_shape(s))]))
}
fn content_type(p: &str, kind: &str) -> String {
    let ext = if kind == "presentation" {
        "main+xml"
    } else {
        "xml"
    };
    format!(
        "<Override xmlns=\"{CT}\" PartName=\"{}\" ContentType=\"{MIME}.{kind}.{ext}\"/>",
        esc(&target(p))
    )
}
fn seed(deck: &Deck, parts: &mut BTreeMap<String, String>) -> (String, Vec<Link>, String) {
    const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";
    const THEME: &str = "ppt/theme/theme1.xml";
    parts.insert(
        "_rels/.rels".into(),
        rel_xml(&[link("rId1", "officeDocument", "ppt/presentation.xml")]),
    );
    parts.insert(
        rel_name(MASTER),
        rel_xml(&[
            link("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
            link("rId2", "theme", "../theme/theme1.xml"),
        ]),
    );
    parts.insert(
        rel_name(SEED_LAYOUT),
        rel_xml(&[link(
            "rId1",
            "slideMaster",
            "../slideMasters/slideMaster1.xml",
        )]),
    );
    parts.insert(MASTER.into(),format!("<p:sldMaster xmlns:p=\"{P}\" xmlns:a=\"{A}\" xmlns:r=\"{R}\"><p:cSld><p:spTree>{}</p:spTree></p:cSld>{}<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>",group(),color_map()));
    parts.insert(SEED_LAYOUT.into(),format!("<p:sldLayout xmlns:p=\"{P}\" xmlns:a=\"{A}\" type=\"blank\" preserve=\"1\"><p:cSld name=\"Blank\"><p:spTree>{}</p:spTree></p:cSld>{}</p:sldLayout>",group(),default_mapping()));
    parts.insert(THEME.into(), theme_xml());
    let ct = format!(
        "<Types xmlns=\"{CT}\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>{}{}{}<Override PartName=\"/{THEME}\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>",
        content_type(PRES, "presentation"),
        content_type(MASTER, "slideMaster"),
        content_type(SEED_LAYOUT, "slideLayout")
    );
    let pres = format!(
        "<p:presentation xmlns:p=\"{P}\" xmlns:r=\"{R}\"><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst></p:sldIdLst><p:sldSz cx=\"{}\" cy=\"{}\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>",
        deck.width as i64, deck.height as i64
    );
    (
        pres,
        vec![link("rId1", "slideMaster", "slideMasters/slideMaster1.xml")],
        ct,
    )
}
fn color_map() -> &'static str {
    "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>"
}
fn theme_xml() -> String {
    let colors = [
        ("dk1", "172F47"),
        ("lt1", "FFFFFF"),
        ("dk2", "304455"),
        ("lt2", "F8FCFA"),
        ("accent1", "087164"),
        ("accent2", "23575C"),
        ("accent3", "C2914D"),
        ("accent4", "40599D"),
        ("accent5", "7C586C"),
        ("accent6", "6E794D"),
        ("hlink", "0758A0"),
        ("folHlink", "7B4B82"),
    ];
    let colors: String = colors
        .iter()
        .map(|(k, v)| format!("<a:{k}><a:srgbClr val=\"{v}\"/></a:{k}>"))
        .collect();
    let font = "<a:latin typeface=\"Aptos\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>";
    let fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
    let line = format!("<a:ln w=\"9525\">{fill}<a:prstDash val=\"solid\"/></a:ln>");
    format!(
        "<a:theme xmlns:a=\"{A}\" name=\"QuickAgent\"><a:themeElements><a:clrScheme name=\"Fieldnotes\">{colors}</a:clrScheme><a:fontScheme name=\"Default\"><a:majorFont>{font}</a:majorFont><a:minorFont>{font}</a:minorFont></a:fontScheme><a:fmtScheme name=\"Default\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst><a:lnStyleLst>{line}{line}{line}</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"
    )
}

pub(super) fn export(deck: &Deck, path: &Path, replace: bool) -> Result<()> {
    ensure!(!deck.slides.is_empty(), "Keep at least one slide");
    if replace {
        ensure!(
            path.symlink_metadata()?.file_type().is_file(),
            "The save target must be a regular file"
        );
    }
    let parent = path.parent().context("No parent directory for export")?;
    let mut file = tempfile::NamedTempFile::new_in(parent)?;
    {
        let mut writer = ZipWriter::new(file.as_file_mut());
        let mut parts = BTreeMap::new();
        let mut zip = deck
            .source
            .as_ref()
            .map(|s| ZipArchive::new(Cursor::new(s.bytes.clone())))
            .transpose()?;
        let (presentation, mut pres_links, types) = if let Some(z) = zip.as_mut() {
            (
                xml(z, PRES)?,
                relationships(z, PRES)?,
                xml(z, "[Content_Types].xml")?,
            )
        } else {
            seed(deck, &mut parts)
        };
        let doc = Document::parse(&presentation)?;
        let root = doc.root_element();
        let ids = child(root, "sldIdLst").context("Missing slide list")?;
        let old_ids: Vec<_> = ids.children().filter(|n| named(*n, "sldId")).collect();
        let original_ids = old_ids
            .iter()
            .map(|n| n.attribute("id"))
            .collect::<Vec<_>>();
        let structural = deck.slides.len() != old_ids.len()
            || deck
                .slides
                .iter()
                .enumerate()
                .any(|(i, s)| !s.primary || s.source != Some(i));
        let mut id_list = String::new();
        let mut additions = String::new();
        let mut note_master = pres_links
            .iter()
            .find(|l| l.is("notesMaster") && !l.external)
            .and_then(|l| part(PRES, &l.target));
        let mut master_xml = None;
        let mut allocate_id = 256_u32;
        let fallback_layout = deck
            .source
            .as_ref()
            .and_then(|s| {
                s.slides.iter().find_map(|q| {
                    q.links
                        .iter()
                        .find(|l| l.is("slideLayout") && !l.external)
                        .and_then(|l| part(&q.path, &l.target))
                })
            })
            .unwrap_or_else(|| SEED_LAYOUT.into());
        for slide in &deck.slides {
            let src = slide
                .source
                .and_then(|i| deck.source.as_ref().map(|s| (&s.slides[i], &s.original[i])));
            let original = src.filter(|_| slide.primary);
            let part_path = if let Some((s, _)) = original {
                s.path.clone()
            } else {
                let dir = src
                    .and_then(|(s, _)| s.path.rsplit_once('/').map(|(d, _)| d))
                    .unwrap_or("ppt/slides");
                new_part(&zip, &parts, dir, "Slide")
            };
            if let Some((s, _)) = original {
                let n = old_ids
                    .iter()
                    .find(|n| {
                        rel_attr(**n, "id") == Some(&s.rid) && n.attribute("id") == Some(&s.id)
                    })
                    .context("Missing original slide ID")?;
                id_list.push_str(&presentation[n.range()]);
            } else {
                while original_ids
                    .iter()
                    .flatten()
                    .any(|i| i.parse::<u32>().ok() == Some(allocate_id))
                {
                    allocate_id += 1;
                }
                let rid = rel_id(&pres_links);
                pres_links.push(link(&rid, "slide", &target(&part_path)));
                id_list.push_str(&format!(
                    "<p:sldId xmlns:p=\"{}\" xmlns:r=\"{R}\" id=\"{allocate_id}\" r:id=\"{rid}\"/>",
                    ids.tag_name().namespace().unwrap_or(P)
                ));
                allocate_id += 1;
                additions.push_str(&content_type(&part_path, "slide"));
            }
            let mut links = src
                .map(|(s, _)| s.links.clone())
                .unwrap_or_else(|| vec![link("rId1", "slideLayout", &target(&fallback_layout))]);
            if let Some((s, old)) = src {
                let z = zip.as_mut().expect("source ZIP");
                let data = xml(z, &s.path)?;
                let updated = edit_slide(&data, slide, old, deck)?;
                if !slide.primary || data != updated {
                    parts.insert(part_path.clone(), updated);
                }
            } else {
                parts.insert(part_path.clone(), slide_xml(slide, deck));
            }
            let note_src = src.and_then(|(s, _)| s.notes.as_ref());
            let note_changed = src.is_none_or(|(_, s)| slide.notes != s.notes);
            let copy_note = !slide.primary && note_src.is_some();
            let add_note = note_src.is_none() && !slide.notes.is_empty();
            if let Some(n) = note_src.filter(|_| slide.primary && note_changed) {
                let data = xml(zip.as_mut().expect("source ZIP"), n)?;
                parts.insert(n.clone(), edit_notes(&data, &slide.notes)?);
            } else if copy_note || add_note {
                let dir = note_src
                    .and_then(|p| p.rsplit_once('/').map(|(d, _)| d))
                    .unwrap_or("ppt/notesSlides");
                let n = new_part(&zip, &parts, dir, "Notes");
                let nxml = if let Some(src) = note_src {
                    let data = xml(zip.as_mut().expect("source ZIP"), src)?;
                    if note_changed {
                        edit_notes(&data, &slide.notes)?
                    } else {
                        data
                    }
                } else {
                    notes_xml(&slide.notes)
                };
                parts.insert(n.clone(), nxml);
                additions.push_str(&content_type(&n, "notesSlide"));
                let mut note_links = match (note_src, zip.as_mut()) {
                    (Some(p), Some(z)) => relationships(z, p)?,
                    _ => vec![],
                };
                if let Some(l) = note_links.iter_mut().find(|l| l.is("slide")) {
                    l.target = target(&part_path);
                } else {
                    note_links.push(link(&rel_id(&note_links), "slide", &target(&part_path)));
                }
                if !note_links.iter().any(|l| l.is("notesMaster")) {
                    if note_master.is_none() {
                        let theme = "ppt/theme/quickagentNotesTheme.xml";
                        let notes = format!(
                            "<p:notesMaster xmlns:p=\"{P}\" xmlns:a=\"{A}\"><p:cSld><p:spTree>{}{}</p:spTree></p:cSld>{}<p:notesStyle/></p:notesMaster>",
                            group(),
                            notes_shape(""),
                            color_map()
                        );
                        parts.insert(NOTES_MASTER.into(), notes);
                        parts.insert(theme.into(), theme_xml());
                        parts.insert(
                            rel_name(NOTES_MASTER),
                            rel_xml(&[link("rId1", "theme", &target(theme))]),
                        );
                        additions.push_str(&content_type(NOTES_MASTER, "notesMaster"));
                        additions.push_str(&format!("<Override xmlns=\"{CT}\" PartName=\"/{theme}\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>"));
                        let rid = rel_id(&pres_links);
                        pres_links.push(link(&rid, "notesMaster", &target(NOTES_MASTER)));
                        master_xml = Some(format!(
                            "<p:notesMasterIdLst xmlns:p=\"{P}\" xmlns:r=\"{R}\"><p:notesMasterId r:id=\"{rid}\"/></p:notesMasterIdLst>"
                        ));
                        note_master = Some(NOTES_MASTER.into());
                    }
                    let rid = rel_id(&note_links);
                    note_links.push(link(
                        &rid,
                        "notesMaster",
                        &target(note_master.as_deref().unwrap()),
                    ));
                }
                parts.insert(rel_name(&n), rel_xml(&note_links));
                if let Some(l) = links.iter_mut().find(|l| l.is("notesSlide")) {
                    l.target = target(&n);
                } else {
                    let rid = rel_id(&links);
                    links.push(link(&rid, "notesSlide", &target(&n)));
                }
            }
            if !slide.primary || add_note {
                parts.insert(rel_name(&part_path), rel_xml(&links));
            }
        }
        if structural || master_xml.is_some() {
            let mut p = vec![];
            if structural {
                p.push((
                    inside(&presentation, ids).context("Unsupported slide list syntax")?,
                    id_list,
                ));
            }
            if let Some(m) = master_xml {
                let at = child(root, "sldMasterIdLst").map_or(ids.range().start, |n| n.range().end);
                p.push((at..at, m));
            }
            parts.insert(PRES.into(), patch(&presentation, p));
            parts.insert(rel_name(PRES), rel_xml(&pres_links));
        }
        if !additions.is_empty() || zip.is_none() {
            let at = types.rfind("</").context("Invalid content types")?;
            parts.insert(
                "[Content_Types].xml".into(),
                patch(&types, vec![(at..at, additions)]),
            );
        }
        if let Some(z) = zip.as_mut() {
            for i in 0..z.len() {
                let part = z.by_index_raw(i)?;
                if !parts.contains_key(part.name()) {
                    writer.raw_copy_file(part)?;
                }
            }
        }
        let opt = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (p, xml) in parts {
            Document::parse(&xml).with_context(|| format!("Invalid generated XML: {p}"))?;
            writer.start_file(p, opt)?;
            writer.write_all(xml.as_bytes())?;
        }
        writer.finish()?;
    }
    file.as_file().sync_all()?;
    if replace {
        file.persist(path)
            .context("Could not replace presentation")?;
    } else if let Err(e) = file.persist_noclobber(path) {
        bail!("Could not export without overwriting: {}", e.error);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn demo_roundtrip_then_edit_and_reorder() {
        let dir = tempfile::tempdir().unwrap();
        let seed = dir.path().join("deck.pptx");
        Deck::demo().export(&seed, false).unwrap();
        let mut d = Deck::open(&seed).unwrap();
        assert_eq!(d.slides.len(), 4);
        assert_eq!(d.slides[0].title(), "The next quarter");
        assert!(d.slides[0].notes.contains("operating thesis"));
        let i = d.slides[0].title_index().unwrap();
        let s = &mut d.slides[0].shapes[i];
        s.text = "A < B & B > C".into();
        s.align = Align::Right;
        s.size = 30.;
        s.xywh[0] = 0.21;
        d.slides[0].notes = "First line\nSecond & last".into();
        let mut dup = d.slides[0].clone();
        dup.primary = false;
        d.slides.swap(0, 1);
        d.slides.remove(2);
        d.slides.push(dup);
        d.slides.push(Deck::blank());
        d.slides[4].notes = "Brand new notes".into();
        let edited = dir.path().join("edited.pptx");
        d.export(&edited, false).unwrap();
        let reread = Deck::open(&edited).unwrap();
        assert_eq!(reread.slides.len(), 5);
        assert_eq!(reread.slides[0].title(), "Three operating priorities");
        for s in &reread.slides[1..=3] {
            if s.title() == "A < B & B > C" {
                let q = &s.shapes[s.title_index().unwrap()];
                assert_eq!(s.notes, "First line\nSecond & last");
                assert_eq!(q.align, Align::Right);
                assert_eq!(q.size, 30.);
                assert!((q.xywh[0] - 0.21).abs() < 0.0001);
            }
        }
        assert_eq!(reread.slides[1].title(), reread.slides[3].title());
        assert_eq!(reread.slides[4].notes, "Brand new notes");
        assert!(d.export(&edited, false).is_err());
    }
    #[test]
    fn no_edit_preserves_original_parts() {
        let dir = tempfile::tempdir().unwrap();
        let a = dir.path().join("a.pptx");
        let b = dir.path().join("b.pptx");
        Deck::demo().export(&a, false).unwrap();
        let d = Deck::open(&a).unwrap();
        d.export(&b, false).unwrap();
        let mut before = ZipArchive::new(File::open(a).unwrap()).unwrap();
        let mut after = ZipArchive::new(File::open(b).unwrap()).unwrap();
        assert_eq!(before.len(), after.len());
        for i in 0..before.len() {
            let mut f = before.by_index(i).unwrap();
            let name = f.name().to_owned();
            let mut x = vec![];
            let mut y = vec![];
            f.read_to_end(&mut x).unwrap();
            after.by_name(&name).unwrap().read_to_end(&mut y).unwrap();
            assert_eq!(x, y, "{name}");
        }
    }
    #[test]
    fn part_resolution_is_package_local() {
        assert_eq!(
            part("ppt/slides/slide1.xml", "../media/image%201.png").as_deref(),
            Some("ppt/media/image 1.png")
        );
        assert_eq!(
            part("ppt/presentation.xml", "/ppt/slides/slide1.xml").as_deref(),
            Some("ppt/slides/slide1.xml")
        );
        for invalid in [
            "../../outside",
            "https://server/file",
            "%5Cfile",
            "%2e%2e/../../x",
        ] {
            assert!(part(PRES, invalid).is_none());
        }
        assert!(
            local_path(Path::new("/root"), r"nested\Slides.PPTX")
                .unwrap()
                .ends_with("nested/Slides.PPTX")
        );
        assert!(
            local_path(Path::new("/root"), "file:///tmp/Quarter%20Plan.pptx")
                .unwrap()
                .ends_with("Quarter Plan.pptx")
        );
    }
}
