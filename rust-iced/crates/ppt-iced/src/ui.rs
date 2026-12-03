use crate::package::{Align, Deck, Shape, Slide, Visual, local_path};
use iced::widget::scrollable::{Direction, Scrollbar};
use iced::widget::{
    Space, button, canvas, column, container, pick_list, responsive, row, scrollable, text,
    text_editor, text_input, tooltip,
};
use iced::{
    Alignment, Color, Element, Event, Length, Pixels, Point, Rectangle, Renderer, Size,
    Subscription, Task, Theme, alignment, mouse,
};
use iced::{event, keyboard};
use quickagent_iced_sdk::{
    cli::StudioLaunchArgs,
    client::normalize_posix_path,
    headless::HeadlessStudioApp,
    theme::{self, Palette, StudioTone},
};
use serde_json::{Value, json};
use std::path::PathBuf;

const CENTER: &str = "ppt:canvas-scroll";
#[derive(Debug, Clone)]
pub enum Msg {
    Path(String),
    Open,
    Drop(PathBuf),
    Opened(Result<(PathBuf, Deck), String>),
    Target(String),
    Save,
    Export,
    Saved(Result<(PathBuf, Option<Deck>), String>),
    Select(usize),
    Step(i32),
    New,
    Duplicate,
    Delete,
    Move(i32),
    Shape(usize),
    Title(String),
    Text(text_editor::Action),
    Notes(text_editor::Action),
    Field(usize, String),
    Apply,
    Align(Align),
    Tone,
    Zoom(i32),
    Fit,
    Present,
    Escape,
    Sync,
    Synced(Result<(), String>),
    PollStudioActions,
    StudioActionsLoaded(u64, Vec<Value>),
}
#[derive(Clone)]
struct SyncClient {
    url: Option<String>,
    id: String,
    workspace: Option<String>,
    token: Option<String>,
}
impl SyncClient {
    fn sync(self, detail: String, prompt_text: String) -> anyhow::Result<()> {
        use anyhow::Context;
        let base = self
            .url
            .as_deref()
            .context("QuickAgent is not connected")?
            .trim_end_matches('/');
        let id = urlencoding::encode(&self.id);
        let client = reqwest::blocking::Client::builder()
            .no_proxy()
            .timeout(std::time::Duration::from_secs(15))
            .build()?;
        let mut req = client.post(format!("{base}/agent/skill-packages/{id}/studio-context"));
        if let Some(t) = self.token {
            req = req.header("x-quickagent-token", t);
        }
        req.json(&json!({"workspace_root":self.workspace,"badge":"PPT","detail":detail,"prompt_text":prompt_text})).send()?.error_for_status()?;
        Ok(())
    }
    fn poll_actions(&self, after_seq: u64) -> (u64, Vec<Value>) {
        let Some(base) = self.url.as_deref() else {
            return (after_seq, Vec::new());
        };
        let url = format!(
            "{}/agent/skill-packages/{}/studio-actions?after_seq={after_seq}",
            base.trim_end_matches('/'),
            urlencoding::encode(&self.id)
        );
        let Ok(client) = reqwest::blocking::Client::builder()
            .no_proxy()
            .timeout(std::time::Duration::from_secs(2))
            .build()
        else {
            return (after_seq, Vec::new());
        };
        let mut req = client.get(url);
        if let Some(ref t) = self.token {
            req = req.header("x-quickagent-token", t);
        }
        let Ok(resp) = req.send() else {
            return (after_seq, Vec::new());
        };
        let Ok(val) = resp.json::<Value>() else {
            return (after_seq, Vec::new());
        };
        let latest = val["latest_seq"].as_u64().unwrap_or(after_seq);
        let actions = val["actions"].as_array().cloned().unwrap_or_default();
        (latest, actions)
    }
}
pub struct Ppt {
    pub tone: StudioTone,
    root: PathBuf,
    api: SyncClient,
    deck: Deck,
    path: Option<PathBuf>,
    input: String,
    target: String,
    slide: usize,
    shape: Option<usize>,
    notes: text_editor::Content,
    body: text_editor::Content,
    fields: [String; 5],
    zoom: Option<i32>,
    present: bool,
    dirty: bool,
    busy: bool,
    status: String,
    last_action_seq: u64,
}
fn work<T: Send + 'static>(
    f: impl FnOnce() -> anyhow::Result<T> + Send + 'static,
    map: impl FnOnce(Result<T, String>) -> Msg + Send + 'static,
) -> Task<Msg> {
    Task::perform(
        async move {
            tokio::task::spawn_blocking(f)
                .await
                .map_err(|e| e.to_string())
                .and_then(|r| r.map_err(|e| format!("{e:#}")))
        },
        map,
    )
}
fn short(s: &str, n: usize) -> String {
    if s.chars().count() > n {
        format!("{}…", s.chars().take(n - 1).collect::<String>())
    } else {
        s.to_owned()
    }
}
fn ctrl<'a>(s: &'a str, msg: Msg, p: Palette) -> button::Button<'a, Msg> {
    button(text(s).size(13))
        .padding([7, 10])
        .style(theme::pill_button(p.bg_subtle, p.bg_hover, p.ink_1, 5.))
        .on_press(msg)
}
fn icon<'a>(s: &'a str, hint: &'a str, msg: Msg, p: Palette) -> Element<'a, Msg> {
    tooltip(
        ctrl(s, msg, p),
        container(text(hint).size(12))
            .padding(6)
            .style(move |_| theme::bordered_card(p.bg_panel, p.border, 5.)),
        tooltip::Position::FollowCursor,
    )
    .into()
}
fn input<'a>(
    name: &str,
    value: &str,
    f: impl Fn(String) -> Msg + 'a,
    p: Palette,
) -> text_input::TextInput<'a, Msg> {
    text_input(name, value)
        .on_input(f)
        .size(13)
        .padding([6, 8])
        .style(move |iced_theme, status| {
            let mut style = theme::studio_input_style(p)(iced_theme, status);
            if p.is_dark {
                style.placeholder = p.ink_2;
            }
            style
        })
}
fn label<'a>(s: &'a str, p: Palette) -> iced::widget::Text<'a> {
    text(s).size(12).color(p.ink_2).font(theme::semibold_font())
}
impl Ppt {
    pub fn start(args: &StudioLaunchArgs) -> (Self, Task<Msg>) {
        let mut app = Self {
            tone: args.theme,
            root: args
                .workspace
                .as_ref()
                .map(PathBuf::from)
                .unwrap_or_else(|| std::env::current_dir().unwrap_or_default()),
            api: SyncClient {
                url: args.kernel_url.clone(),
                id: args.plugin_id.clone(),
                workspace: args.workspace.clone(),
                token: args.auth_token.clone(),
            },
            deck: Deck::demo(),
            path: None,
            input: args.file.clone().unwrap_or_default(),
            target: "Fieldnotes.pptx".into(),
            slide: 0,
            shape: None,
            notes: text_editor::Content::new(),
            body: text_editor::Content::new(),
            fields: Default::default(),
            zoom: None,
            present: false,
            dirty: false,
            busy: false,
            status: "Demo deck · 16:9".into(),
            last_action_seq: 0,
        };
        app.goto(0);
        let task = if app.input.is_empty() {
            Task::none()
        } else {
            app.open()
        };
        (app, task)
    }
    fn active(&self) -> &Slide {
        &self.deck.slides[self.slide]
    }
    fn selected(&self) -> Option<&Shape> {
        self.shape.and_then(|i| self.active().shapes.get(i))
    }
    fn file_name(&self) -> String {
        self.path
            .as_ref()
            .and_then(|p| p.file_name())
            .map(|n| n.to_string_lossy().into_owned())
            .unwrap_or_else(|| "Fieldnotes.pptx".to_owned())
    }
    fn goto(&mut self, i: usize) {
        self.slide = i.min(self.deck.slides.len() - 1);
        self.notes = text_editor::Content::with_text(&self.active().notes);
        if let Some(i) = self.active().title_index() {
            self.select_shape(i);
        } else {
            self.shape = None;
            self.body = text_editor::Content::new();
            self.fields = Default::default();
        }
    }
    fn select_shape(&mut self, i: usize) {
        if let Some(s) = self.active().shapes.get(i) {
            let body = text_editor::Content::with_text(&s.text);
            let [x, y, w, h] = s.xywh;
            let fields = [
                format!("{:.1}", x * 100.),
                format!("{:.1}", y * 100.),
                format!("{:.1}", w * 100.),
                format!("{:.1}", h * 100.),
                format!("{:.1}", s.size),
            ];
            self.body = body;
            self.fields = fields;
            self.shape = Some(i);
        }
    }
    fn open(&mut self) -> Task<Msg> {
        if self.busy {
            return Task::none();
        }
        if self.dirty {
            self.status = "Save or export the current deck before opening another file".into();
            return Task::none();
        }
        let (root, input) = (self.root.clone(), self.input.clone());
        self.busy = true;
        self.status = "Opening presentation…".into();
        work(
            move || {
                let path = local_path(&root, &input)?.canonicalize()?;
                let deck = Deck::open(&path)?;
                Ok((path, deck))
            },
            Msg::Opened,
        )
    }
    fn save(&mut self, replace: bool) -> Task<Msg> {
        if self.busy {
            return Task::none();
        }
        let path = self.path.clone().filter(|_| replace);
        let (root, target, deck) = (self.root.clone(), self.target.clone(), self.deck.clone());
        self.busy = true;
        self.status = "Writing PPTX package…".into();
        work(
            move || {
                if let Some(path) = path {
                    deck.export(&path, true)?;
                    let reopened = Deck::open(&path)?;
                    Ok((path, Some(reopened)))
                } else {
                    let path = local_path(&root, &target)?;
                    deck.export(&path, false)?;
                    let reopened = Deck::open(&path)?;
                    Ok((path, Some(reopened)))
                }
            },
            Msg::Saved,
        )
    }
    fn mark(&mut self) {
        self.dirty = true;
        self.status = "Unsaved changes".into();
    }
    fn resize_canvas(&self) -> Task<Msg> {
        iced::widget::operation::scroll_to(CENTER, scrollable::AbsoluteOffset { x: 0., y: 0. })
    }
    pub fn update_ui(&mut self, msg: Msg) -> Task<Msg> {
        if self.busy
            && !matches!(
                msg,
                Msg::Opened(_)
                    | Msg::Saved(_)
                    | Msg::Synced(_)
                    | Msg::Tone
                    | Msg::Zoom(_)
                    | Msg::Fit
                    | Msg::Present
                    | Msg::Escape
            )
        {
            return Task::none();
        }
        match msg {
            Msg::Path(s) => self.input = s,
            Msg::Open => return self.open(),
            Msg::Drop(p) => {
                self.input = p.to_string_lossy().into_owned();
                return self.open();
            }
            Msg::Opened(r) => {
                self.busy = false;
                match r {
                    Ok((p, d)) => {
                        self.target = format!(
                            "{}-edited.pptx",
                            p.file_stem().unwrap_or_default().to_string_lossy()
                        );
                        self.path = Some(p);
                        self.deck = d;
                        self.goto(0);
                        self.status = "Presentation opened".into();
                    }
                    Err(e) => self.status = e,
                }
            }
            Msg::Target(s) => self.target = s,
            Msg::Save => return self.save(true),
            Msg::Export => return self.save(false),
            Msg::Saved(r) => {
                self.busy = false;
                match r {
                    Ok((p, d)) => {
                        self.status = format!(
                            "Saved {}",
                            p.file_name().unwrap_or_default().to_string_lossy()
                        );
                        self.input = normalize_posix_path(&p.to_string_lossy());
                        self.target = format!(
                            "{}-copy.pptx",
                            p.file_stem().unwrap_or_default().to_string_lossy()
                        );
                        self.path = Some(p);
                        self.dirty = false;
                        if let Some(d) = d {
                            self.deck = d;
                            self.goto(self.slide);
                        }
                    }
                    Err(e) => self.status = e,
                }
            }
            Msg::Select(i) => self.goto(i),
            Msg::Step(d) => self.goto(self.slide.saturating_add_signed(d as isize)),
            Msg::New | Msg::Duplicate => {
                if self.deck.slides.len() >= 500 {
                    self.status = "The native editor is limited to 500 slides".into();
                    return Task::none();
                }
                let mut s = if matches!(msg, Msg::New) {
                    Deck::blank()
                } else {
                    self.active().clone()
                };
                s.primary = false;
                self.deck.slides.insert(self.slide + 1, s);
                self.goto(self.slide + 1);
                self.mark();
            }
            Msg::Delete => {
                if self.deck.slides.len() > 1 {
                    self.deck.slides.remove(self.slide);
                    self.goto(self.slide);
                    self.mark();
                } else {
                    self.status = "Keep at least one slide".into();
                }
            }
            Msg::Move(d) => {
                let dest = self
                    .slide
                    .saturating_add_signed(d as isize)
                    .min(self.deck.slides.len() - 1);
                if dest != self.slide {
                    self.deck.slides.swap(self.slide, dest);
                    self.goto(dest);
                    self.mark();
                }
            }
            Msg::Shape(i) => self.select_shape(i),
            Msg::Title(s) => {
                if let Some(i) = self.active().title_index() {
                    if self.deck.slides[self.slide].shapes[i].text != s {
                        self.deck.slides[self.slide].shapes[i].text = s.clone();
                        if self.shape == Some(i) {
                            self.body = text_editor::Content::with_text(&s);
                        }
                        self.mark();
                    }
                }
            }
            Msg::Text(a) => {
                if let Some(i) = self
                    .shape
                    .filter(|_| self.selected().is_some_and(|s| s.text_box))
                {
                    let edit = a.is_edit();
                    self.body.perform(a);
                    if edit {
                        self.deck.slides[self.slide].shapes[i].text = editor_text(&self.body);
                        self.mark();
                    }
                }
            }
            Msg::Notes(a) => {
                let edit = a.is_edit();
                self.notes.perform(a);
                if edit {
                    self.deck.slides[self.slide].notes = editor_text(&self.notes);
                    self.mark();
                }
            }
            Msg::Field(i, s) => {
                if let Some(f) = self.fields.get_mut(i) {
                    *f = s;
                }
            }
            Msg::Apply => {
                if let Some(i) = self.shape {
                    let v = self
                        .fields
                        .iter()
                        .map(|s| s.parse::<f32>())
                        .collect::<Result<Vec<_>, _>>();
                    match v {
                        Ok(v)
                            if v.iter().all(|f| f.is_finite())
                                && (-200. ..=200.).contains(&v[0])
                                && (-200. ..=200.).contains(&v[1])
                                && (0.1..=300.).contains(&v[2])
                                && (0.1..=300.).contains(&v[3])
                                && (1. ..=400.).contains(&v[4]) =>
                        {
                            let s = &mut self.deck.slides[self.slide].shapes[i];
                            if s.text_box {
                                s.xywh = [v[0] / 100., v[1] / 100., v[2] / 100., v[3] / 100.];
                                s.size = v[4];
                                self.mark();
                            }
                        }
                        _ => self.status = "Invalid position, dimensions or point size".into(),
                    }
                }
            }
            Msg::Align(align) => {
                if let Some(i) = self
                    .shape
                    .filter(|_| self.selected().is_some_and(|s| s.text_box))
                {
                    self.deck.slides[self.slide].shapes[i].align = align;
                    self.mark();
                }
            }
            Msg::Tone => self.tone = self.tone.next(),
            Msg::Zoom(d) => {
                self.zoom = Some((self.zoom.unwrap_or(100) + d).clamp(50, 200));
                return self.resize_canvas();
            }
            Msg::Fit => {
                self.zoom = None;
                return self.resize_canvas();
            }
            Msg::Present => {
                self.present = !self.present;
                self.zoom = None;
                return self.resize_canvas();
            }
            Msg::Escape => {
                self.present = false;
                self.zoom = None;
                return self.resize_canvas();
            }
            Msg::Sync => {
                let s = self.active();
                let api = self.api.clone();
                let page = format!("{} / {}", self.slide + 1, self.deck.slides.len());
                let file = self
                    .path
                    .as_ref()
                    .map(|p| normalize_posix_path(&p.to_string_lossy()))
                    .unwrap_or_else(|| self.file_name());
                let detail = format!("Slide {page} · {}", short(s.title(), 80));
                let outlines = s
                    .shapes
                    .iter()
                    .take(30)
                    .map(|s| format!("- {}: {}", short(&s.name, 48), short(&s.text, 110)))
                    .collect::<Vec<_>>()
                    .join("\n");
                let prompt = format!(
                    "Presentation: {file}\nSlide: {page}\nTitle: {}\nElements:\n{outlines}\nSpeaker notes: {}",
                    short(s.title(), 180),
                    short(&s.notes, 3000)
                );
                self.busy = true;
                self.status = "Syncing slide…".into();
                return work(move || api.sync(detail, prompt), Msg::Synced);
            }
            Msg::Synced(r) => {
                self.busy = false;
                self.status = r.map_or_else(|e| e, |_| "Slide synced to AI".into());
            }
            Msg::PollStudioActions => {
                if self.api.url.is_none() {
                    return Task::none();
                }
                let api = self.api.clone();
                let after_seq = self.last_action_seq;
                return Task::perform(
                    async move {
                        tokio::task::spawn_blocking(move || api.poll_actions(after_seq))
                            .await
                            .unwrap_or((after_seq, Vec::new()))
                    },
                    |(latest, actions)| Msg::StudioActionsLoaded(latest, actions),
                );
            }
            Msg::StudioActionsLoaded(latest, actions) => {
                if latest > self.last_action_seq {
                    self.last_action_seq = latest;
                }
                let mut tasks = Vec::new();
                for act in actions {
                    if let Some(kind) = act["action"].as_str() {
                        tasks.push(self.apply_studio_action(kind, &act["params"]));
                    }
                }
                return Task::batch(tasks);
            }
        }
        Task::none()
    }
    fn apply_studio_action(&mut self, action: &str, params: &Value) -> Task<Msg> {
        if action != "focus_view" {
            return Task::none();
        }
        if let Some(path) = params["path"].as_str().filter(|s| !s.trim().is_empty()) {
            let norm = normalize_posix_path(path);
            let cur = self
                .path
                .as_ref()
                .map(|p| normalize_posix_path(&p.to_string_lossy()))
                .unwrap_or_default();
            if cur != norm && !self.dirty {
                self.input = norm;
                return self.open();
            }
        }
        if let Some(slide_no) = params["slide"].as_u64() {
            let idx = (slide_no.saturating_sub(1) as usize).min(self.deck.slides.len().saturating_sub(1));
            self.goto(idx);
            self.status = format!("AI focused slide {}", self.slide + 1);
        }
        if let Some(shape_idx) = params["element_index"]
            .as_u64()
            .or_else(|| params["shape"].as_u64())
        {
            self.select_shape(shape_idx as usize);
        } else if let Some(q) = params["query"].as_str().filter(|s| !s.trim().is_empty()) {
            let needle = q.trim().to_ascii_lowercase();
            'outer: for (si, slide) in self.deck.slides.iter().enumerate() {
                for (ei, sh) in slide.shapes.iter().enumerate() {
                    if sh.text.to_ascii_lowercase().contains(&needle) {
                        self.goto(si);
                        self.select_shape(ei);
                        self.status = format!("AI found `{q}` on slide {}", si + 1);
                        break 'outer;
                    }
                }
            }
        }
        Task::none()
    }
    fn sidebar(&self, p: Palette) -> Element<'_, Msg> {
        let mut list = column![].spacing(9).padding([1, 7]);
        for (i, s) in self.deck.slides.iter().enumerate() {
            let selected = i == self.slide;
            let w = 148.;
            let h = (w * self.deck.height / self.deck.width).clamp(48., 124.);
            let thumb = canvas(Paint {
                slide: s,
                selected: None,
                base_width: self.deck.width,
                interactive: false,
            })
            .width(w)
            .height(h);
            let caption = row![
                text(format!("{:02}", i + 1))
                    .size(11)
                    .color(p.ink_2)
                    .font(theme::mono_font()),
                container(text(short(s.title(), 20)).size(11).color(p.ink_1))
                    .width(127)
                    .clip(true)
            ]
            .spacing(6)
            .align_y(Alignment::Center);
            list = list.push(
                button(column![thumb, caption].spacing(5))
                    .padding(6)
                    .on_press(Msg::Select(i))
                    .style(theme::pill_button(
                        if selected { p.brand_soft } else { p.bg_subtle },
                        p.bg_hover,
                        p.ink_1,
                        5.,
                    )),
            );
        }
        let controls = row![
            icon("+", "Add slide", Msg::New, p),
            icon("⧉", "Duplicate slide", Msg::Duplicate, p),
            icon("×", "Delete slide", Msg::Delete, p),
            icon("↑", "Move slide up", Msg::Move(-1), p),
            icon("↓", "Move slide down", Msg::Move(1), p)
        ]
        .spacing(2);
        container(
            column![
                container(row![
                    label("SLIDES", p),
                    Space::new().width(Length::Fill),
                    text(self.deck.slides.len()).size(12).color(p.ink_2)
                ])
                .padding([0, 7]),
                container(controls).padding([0, 6]),
                scrollable(list).height(Length::Fill).width(Length::Fill)
            ]
            .spacing(9),
        )
        .padding([11, 4])
        .width(199)
        .height(Length::Fill)
        .style(move |_| theme::flat_surface(p.bg_panel, 0.))
        .into()
    }
    fn inspector(&self, p: Palette) -> Element<'_, Msg> {
        let slide = self.active();
        let title = slide
            .title_index()
            .and_then(|i| slide.shapes.get(i))
            .map_or("", |s| s.text.as_str());
        let mut body = column![
            label("SLIDE TITLE", p),
            if slide.title_index().is_some() {
                Element::from(input("Title", title, Msg::Title, p))
            } else {
                Element::from(
                    text("No editable title placeholder")
                        .size(12)
                        .color(p.ink_2),
                )
            },
            theme::divider_h(p),
            label("OUTLINE", p)
        ]
        .spacing(7);
        let mut outline = column![].spacing(2);
        for (i, s) in slide.shapes.iter().enumerate() {
            if s.text_box || matches!(s.visual, Visual::Image(_) | Visual::Unsupported) {
                let name = if s.text.trim().is_empty() {
                    s.name.as_str()
                } else {
                    s.text.lines().next().unwrap_or_default()
                };
                let current = self.shape == Some(i);
                outline = outline.push(
                    button(text(short(name, 29)).size(12))
                        .padding([4, 6])
                        .on_press(Msg::Shape(i))
                        .width(Length::Fill)
                        .style(theme::pill_button(
                            if current { p.brand_soft } else { p.bg_card },
                            p.bg_hover,
                            p.ink_1,
                            4.,
                        )),
                );
            }
        }
        body = body.push(scrollable(outline).height(93).width(Length::Fill));
        if let Some(s) = self.selected().filter(|s| s.text_box) {
            body = body
                .push(theme::divider_h(p))
                .push(label("TEXT BOX", p))
                .push(
                    text_editor(&self.body)
                        .on_action(Msg::Text)
                        .padding(7)
                        .height(66)
                        .size(13)
                        .style(theme::studio_editor_style(p)),
                );
            let field = |i: usize, l: &'static str| {
                column![
                    label(l, p),
                    input(l, self.fields[i].as_str(), move |s| Msg::Field(i, s), p)
                        .on_submit(Msg::Apply)
                ]
                .spacing(3)
                .width(Length::Fill)
            };
            body = body.push(
                row![
                    field(0, "X %"),
                    field(1, "Y %"),
                    field(2, "W %"),
                    field(3, "H %")
                ]
                .spacing(4),
            );
            body = body.push(
                row![
                    field(4, "Size (pt)"),
                    column![
                        label("ALIGN", p),
                        pick_list(Align::ALL, Some(s.align), Msg::Align)
                            .text_size(12)
                            .padding([6, 8])
                            .width(Length::Fill)
                    ]
                    .spacing(3)
                    .width(Length::Fill),
                    ctrl("Apply", Msg::Apply, p)
                ]
                .spacing(5)
                .align_y(Alignment::End),
            );
        }
        body = body
            .push(theme::divider_h(p))
            .push(label("SPEAKER NOTES", p))
            .push(
                text_editor(&self.notes)
                    .on_action(Msg::Notes)
                    .padding(7)
                    .height(92)
                    .size(13)
                    .style(theme::studio_editor_style(p)),
            );
        container(scrollable(body).width(Length::Fill).height(Length::Fill))
            .padding([11, 12])
            .width(272)
            .height(Length::Fill)
            .style(move |_| theme::flat_surface(p.bg_panel, 0.))
            .into()
    }
    fn center(&self, p: Palette) -> Element<'_, Msg> {
        let warning = self.active().unsupported;
        let center = responsive(move |size| {
            let avail = Size::new((size.width - 28.).max(1.), (size.height - 28.).max(1.));
            let aspect = (self.deck.width / self.deck.height).clamp(0.05, 20.);
            let w = if let Some(z) = self.zoom {
                (self.deck.width / 9525.).clamp(200., 1800.) * z as f32 / 100.
            } else {
                avail.width.min(avail.height * aspect)
            };
            let h = (w / aspect).max(1.);
            let paint = canvas(Paint {
                slide: self.active(),
                selected: (!self.present).then_some(self.shape).flatten(),
                base_width: self.deck.width,
                interactive: !self.present,
            })
            .width(w)
            .height(h);
            let paper = container(paint)
                .style(move |_| theme::bordered_card(Color::WHITE, p.border_strong, 0.));
            let inner = container(paper)
                .center_x(size.width.max(w + 26.))
                .center_y(size.height.max(h + 26.));
            scrollable(inner)
                .id(CENTER)
                .direction(Direction::Both {
                    vertical: Scrollbar::new().width(7),
                    horizontal: Scrollbar::new().width(7),
                })
                .width(Length::Fill)
                .height(Length::Fill)
                .into()
        });
        let bar = row![
            label(
                if self.present {
                    "PRESENTATION"
                } else {
                    "SLIDE CANVAS"
                },
                p
            ),
            Space::new().width(Length::Fill),
            icon("‹", "Previous slide", Msg::Step(-1), p),
            text(format!("{} / {}", self.slide + 1, self.deck.slides.len()))
                .size(12)
                .color(p.ink_2),
            icon("›", "Next slide", Msg::Step(1), p)
        ]
        .spacing(8)
        .align_y(Alignment::Center);
        let mut body = column![container(bar).padding([8, 13]), center]
            .height(Length::Fill)
            .width(Length::Fill);
        if warning {
            body=body.push(container(text("Approximate preview · Complex objects preserved. Use the host’s Web ↗ for full rendering.").size(12).color(p.ink_1)).padding([7,12]));
        }
        container(body)
            .width(Length::Fill)
            .height(Length::Fill)
            .style(move |_| theme::flat_surface(p.bg_subtle, 0.))
            .into()
    }
    pub fn view_ui(&self) -> Element<'_, Msg> {
        let p = self.tone.palette();
        let file = format!(
            "{}{}",
            short(&self.file_name(), 28),
            if self.dirty { " •" } else { "" }
        );
        let zoom = self.zoom.map_or_else(|| "Fit".into(), |n| format!("{n}%"));
        let top = row![
            text("PPTX")
                .size(12)
                .color(p.brand)
                .font(theme::bold_font()),
            text(file).size(19).font(theme::bold_font()),
            Space::new().width(Length::Fill),
            icon("−", "Zoom out", Msg::Zoom(-10), p),
            button(text(zoom).size(13))
                .padding([7, 9])
                .width(55)
                .style(theme::pill_button(p.bg_subtle, p.bg_hover, p.ink_1, 5.))
                .on_press(Msg::Fit),
            icon("+", "Zoom in", Msg::Zoom(10), p),
            ctrl(
                if self.present {
                    "Exit preview"
                } else {
                    "Present"
                },
                Msg::Present,
                p
            ),
            ctrl(self.tone.label(), Msg::Tone, p),
            button(text("Sync AI").size(13))
                .padding([7, 12])
                .style(theme::primary_button(p))
                .on_press(Msg::Sync)
        ]
        .spacing(7)
        .align_y(Alignment::Center);
        let paths = row![
            input("Local or workspace .pptx", &self.input, Msg::Path, p)
                .on_submit(Msg::Open)
                .width(Length::Fill),
            ctrl("Open", Msg::Open, p),
            ctrl("Save", Msg::Save, p),
            input("Export path", &self.target, Msg::Target, p)
                .on_submit(Msg::Export)
                .width(182),
            ctrl("Export PPTX", Msg::Export, p)
        ]
        .spacing(7)
        .align_y(Alignment::Center);
        let mut header = column![top].spacing(8);
        if !self.present {
            header = header.push(paths);
        }
        let work = if self.present {
            row![self.center(p)]
        } else {
            row![
                self.sidebar(p),
                theme::divider_v(p),
                self.center(p),
                theme::divider_v(p),
                self.inspector(p)
            ]
        };
        let footer = row![
            container(text(short(&self.status, 106)).size(12).color(p.ink_2))
                .width(Length::Fill)
                .clip(true),
            text(format!(
                "{} elements · {} slide{}",
                self.active().shapes.len(),
                self.deck.slides.len(),
                if self.deck.slides.len() == 1 { "" } else { "s" }
            ))
            .size(12)
            .color(p.ink_2)
        ]
        .spacing(9);
        container(column![
            container(header).padding([10, 14]),
            theme::divider_h(p),
            work.height(Length::Fill),
            theme::divider_h(p),
            container(footer).padding([6, 14])
        ])
        .width(Length::Fill)
        .height(Length::Fill)
        .style(move |_| theme::flat_surface(p.bg_canvas, 0.))
        .into()
    }
}
fn editor_text(editor: &text_editor::Content) -> String {
    editor
        .lines()
        .map(|l| l.text.into_owned())
        .collect::<Vec<_>>()
        .join("\n")
}
fn rgb(c: u32) -> Color {
    Color::from_rgb8((c >> 16) as u8, (c >> 8) as u8, c as u8)
}
fn rect(s: &Shape, sz: Size) -> Rectangle {
    Rectangle {
        x: s.xywh[0] * sz.width,
        y: s.xywh[1] * sz.height,
        width: s.xywh[2] * sz.width,
        height: s.xywh[3] * sz.height,
    }
}

fn ellipse(r: Rectangle) -> canvas::Path {
    canvas::Path::new(|p| {
        let center = Point::new(r.center_x(), r.center_y());
        for i in 0..48 {
            let angle = i as f32 * std::f32::consts::TAU / 48.;
            let point = Point::new(
                center.x + angle.cos() * r.width / 2.,
                center.y + angle.sin() * r.height / 2.,
            );
            if i == 0 {
                p.move_to(point);
            } else {
                p.line_to(point);
            }
        }
        p.close();
    })
}
struct Paint<'a> {
    slide: &'a Slide,
    selected: Option<usize>,
    base_width: f32,
    interactive: bool,
}
impl canvas::Program<Msg> for Paint<'_> {
    type State = ();
    fn update(
        &self,
        _: &mut (),
        event: &Event,
        bounds: Rectangle,
        cursor: mouse::Cursor,
    ) -> Option<canvas::Action<Msg>> {
        if !self.interactive
            || !matches!(
                event,
                Event::Mouse(mouse::Event::ButtonPressed(mouse::Button::Left))
            )
        {
            return None;
        }
        let p = cursor.position_in(bounds)?;
        self.slide
            .shapes
            .iter()
            .rposition(|s| rect(s, bounds.size()).contains(p))
            .map(|i| canvas::Action::publish(Msg::Shape(i)).and_capture())
    }
    fn draw(
        &self,
        _: &(),
        renderer: &Renderer,
        _: &Theme,
        bounds: Rectangle,
        _: mouse::Cursor,
    ) -> Vec<canvas::Geometry> {
        let sz = bounds.size();
        let mut f = canvas::Frame::new(renderer, sz);
        f.fill_rectangle(Point::ORIGIN, sz, rgb(self.slide.background));
        for (i, s) in self.slide.shapes.iter().enumerate() {
            let r = rect(s, sz);
            let Some(clip) = r.intersection(&Rectangle::with_size(sz)) else {
                continue;
            };
            if clip.width < 1. || clip.height < 1. {
                continue;
            }
            let pos = Point::new(r.x, r.y);
            match &s.visual {
                Visual::Rect => {
                    if let Some(c) = s.fill {
                        f.fill_rectangle(pos, r.size(), rgb(c));
                    }
                }
                Visual::Oval => {
                    if let Some(c) = s.fill {
                        f.fill(&ellipse(r), rgb(c));
                    }
                }
                Visual::Image(h) => f.draw_image(r, h),
                Visual::Unsupported => {
                    f.fill_rectangle(clip.position(), clip.size(), rgb(0xe5e9ed));
                    f.stroke_rectangle(
                        clip.position(),
                        clip.size(),
                        canvas::Stroke::default().with_color(rgb(0x6f8396)),
                    );
                    if clip.width > 89. && clip.height > 18. {
                        f.fill_text(canvas::Text {
                            content: "Web preview".into(),
                            position: Point::new(clip.x + 5., clip.y + 3.),
                            size: Pixels(11.),
                            color: rgb(0x2a4359),
                            ..Default::default()
                        });
                    }
                }
            }
            if !s.text.is_empty() && s.text_box {
                let px = (s.size * 12_700. / self.base_width * sz.width).clamp(1., 320.);
                let (ax, x) = match s.align {
                    Align::Left => (iced::widget::text::Alignment::Left, 0.),
                    Align::Center => (iced::widget::text::Alignment::Center, r.width / 2.),
                    Align::Right => (iced::widget::text::Alignment::Right, r.width),
                };
                let content = if s.bullets {
                    s.text
                        .lines()
                        .map(|l| format!("•  {l}"))
                        .collect::<Vec<_>>()
                        .join("\n")
                } else {
                    s.text.clone()
                };
                f.with_clip(clip, |f| {
                    f.fill_text(canvas::Text {
                        content,
                        position: Point::new(r.x + x, r.y),
                        max_width: r.width,
                        size: Pixels(px),
                        color: rgb(s.fg),
                        align_x: ax,
                        align_y: alignment::Vertical::Top,
                        font: if s.bold {
                            theme::bold_font()
                        } else {
                            theme::ui_font()
                        },
                        shaping: iced::widget::text::Shaping::Advanced,
                        ..Default::default()
                    });
                });
            }
            if self.selected == Some(i) {
                f.stroke_rectangle(
                    clip.position(),
                    clip.size(),
                    canvas::Stroke::default()
                        .with_width(1.)
                        .with_color(rgb(0x15836e)),
                );
            }
        }
        vec![f.into_geometry()]
    }
}
pub fn subscription(ppt: &Ppt) -> Subscription<Msg> {
    Subscription::batch([
        event::listen_with(|e, _, _| match e {
            Event::Window(iced::window::Event::FileDropped(p)) => Some(Msg::Drop(p)),
            Event::Keyboard(keyboard::Event::KeyPressed {
                key: keyboard::Key::Named(keyboard::key::Named::Escape),
                ..
            }) => Some(Msg::Escape),
            _ => None,
        }),
        if ppt.present {
            event::listen_with(|e, _, _| key(e))
        } else {
            event::listen_with(|e, status, _| {
                if status == event::Status::Ignored {
                    key(e)
                } else {
                    None
                }
            })
        },
        if ppt.api.url.is_some() {
            iced::time::every(std::time::Duration::from_millis(800))
                .map(|_| Msg::PollStudioActions)
        } else {
            Subscription::none()
        },
    ])
}
fn key(e: Event) -> Option<Msg> {
    use keyboard::key::Named::*;
    match e {
        Event::Keyboard(keyboard::Event::KeyPressed {
            key: keyboard::Key::Named(k),
            ..
        }) => match k {
            PageUp => Some(Msg::Step(-1)),
            PageDown => Some(Msg::Step(1)),
            ArrowLeft | ArrowUp => Some(Msg::Step(-1)),
            ArrowRight | ArrowDown => Some(Msg::Step(1)),
            _ => None,
        },
        _ => None,
    }
}
impl HeadlessStudioApp for Ppt {
    type Message = Msg;
    fn studio_name() -> &'static str {
        "ppt-iced"
    }
    fn presets() -> &'static [&'static str] {
        &["light", "dark", "present", "milestones"]
    }
    fn boot_headless(args: &StudioLaunchArgs) -> (Self, Task<Msg>) {
        Self::start(args)
    }
    fn apply_preset(&mut self, name: &str) -> Task<Msg> {
        match name {
            "light" => self.tone = StudioTone::PureWhite,
            "dark" => self.tone = StudioTone::Dark,
            "present" => self.present = true,
            "milestones" => self.goto(2),
            _ => {}
        }
        Task::none()
    }
    fn set_tone(&mut self, tone: StudioTone) {
        self.tone = tone;
    }
    fn tone(&self) -> StudioTone {
        self.tone
    }
    fn update(&mut self, m: Msg) -> Task<Msg> {
        self.update_ui(m)
    }
    fn view(&self) -> Element<'_, Msg> {
        self.view_ui()
    }
    fn info_json(&self) -> Value {
        json!({"studio":Self::studio_name(),"theme":self.tone.as_str(),"slide":self.slide+1,"slides":self.deck.slides.len(),"title":self.active().title(),"notes":self.active().notes,"present":self.present,"status":self.status})
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn edits_mark_dirty_and_navigation_keeps_slide_notes() {
        let (mut s, _) = Ppt::start(&StudioLaunchArgs::default_for("ppt"));
        let _ = s.update_ui(Msg::Title("Quarter review".into()));
        assert!(s.dirty);
        let old = s.active().notes.clone();
        let _ = s.update_ui(Msg::Duplicate);
        assert_eq!(s.active().notes, old);
        let _ = s.update_ui(Msg::Move(-1));
        assert_eq!(s.slide, 0);
        let _ = s.update_ui(Msg::Delete);
        assert_eq!(s.deck.slides.len(), 4);
        assert_eq!(s.active().title(), "Quarter review");
    }
}
