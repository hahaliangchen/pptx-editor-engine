//! Universal zero-window `--headless` / `--headless-repl` JSONL protocol driver
//! for external QuickAgent Iced studios.
//!
//! Any studio implementing `HeadlessStudioApp` automatically works with
//! QuickAgent's built-in `headless_ui.*` verification tools without opening OS windows.

use crate::cli::StudioLaunchArgs;
use crate::theme::StudioTone;
use anyhow::{Context, Result, anyhow};
use iced::advanced::renderer::Headless as _;
use iced::advanced::widget::operation::{Focusable, Operation, Scrollable, TextInput};
use iced::keyboard::{self, Key, Location, Modifiers, key::Named};
use iced::mouse;
use iced::{Element, Event, Pixels, Point, Rectangle, Size, Task, Theme, Vector};
use iced_runtime::Action;
use iced_runtime::futures::futures::StreamExt as _;
use iced_runtime::user_interface::{self, UserInterface};
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};
use std::collections::VecDeque;
use std::io::{BufRead, Write};
use std::path::Path;
use std::time::Duration;

pub trait HeadlessStudioApp: Sized + 'static {
    type Message: Send + 'static;

    fn studio_name() -> &'static str;
    fn presets() -> &'static [&'static str];
    fn boot_headless(args: &StudioLaunchArgs) -> (Self, Task<Self::Message>);
    fn apply_preset(&mut self, preset: &str) -> Task<Self::Message>;
    fn set_tone(&mut self, tone: StudioTone);
    fn tone(&self) -> StudioTone;
    fn update(&mut self, message: Self::Message) -> Task<Self::Message>;
    fn view(&self) -> Element<'_, Self::Message>;
    fn theme(&self) -> Theme {
        self.tone().iced_theme()
    }
    fn info_json(&self) -> Value {
        json!({
            "studio": Self::studio_name(),
            "theme": self.tone().as_str(),
        })
    }
}

#[derive(Debug, Clone, Deserialize)]
#[serde(tag = "op", rename_all = "snake_case")]
pub enum HeadlessAction {
    State {
        name: String,
    },
    Theme {
        name: String,
    },
    Resize {
        width: f32,
        height: f32,
    },
    Scale {
        factor: f32,
    },
    Move {
        x: f32,
        y: f32,
    },
    Click {
        x: f32,
        y: f32,
        #[serde(default)]
        button: Option<String>,
    },
    ClickText {
        text: String,
        #[serde(default)]
        index: usize,
        #[serde(default)]
        exact: bool,
    },
    Scroll {
        x: f32,
        y: f32,
        #[serde(default)]
        dx: f32,
        #[serde(default)]
        dy: f32,
    },
    Type {
        text: String,
    },
    Key {
        key: String,
        #[serde(default)]
        ctrl: bool,
        #[serde(default)]
        shift: bool,
        #[serde(default)]
        alt: bool,
        #[serde(default)]
        logo: bool,
    },
    Wait {
        ms: u64,
    },
    DumpTree {
        #[serde(default)]
        filter: Option<String>,
        #[serde(default)]
        kind: Option<String>,
    },
    FindText {
        text: String,
        #[serde(default)]
        exact: bool,
    },
    Screenshot {
        out: String,
        #[serde(default)]
        crop: Option<[f32; 4]>,
        #[serde(default)]
        zoom: Option<u32>,
    },
    Info {},
    Quit {},
}

#[derive(Debug, Clone, Serialize)]
pub struct TreeNode {
    pub kind: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    pub x: f32,
    pub y: f32,
    pub width: f32,
    pub height: f32,
    pub cx: f32,
    pub cy: f32,
}

struct TreeCollector {
    nodes: Vec<TreeNode>,
}

impl TreeCollector {
    fn new() -> Self {
        Self { nodes: Vec::new() }
    }

    fn push_node(
        &mut self,
        kind: &'static str,
        id: Option<&iced::widget::Id>,
        bounds: Rectangle,
        text: Option<String>,
    ) {
        if bounds.width <= 0.0 || bounds.height <= 0.0 {
            return;
        }
        let round1 = |v: f32| (v * 10.0).round() / 10.0;
        self.nodes.push(TreeNode {
            kind,
            id: id.map(|v| format!("{v:?}")),
            text,
            x: round1(bounds.x),
            y: round1(bounds.y),
            width: round1(bounds.width),
            height: round1(bounds.height),
            cx: round1(bounds.x + bounds.width * 0.5),
            cy: round1(bounds.y + bounds.height * 0.5),
        });
    }
}

impl Operation<()> for TreeCollector {
    fn traverse(&mut self, operate: &mut dyn FnMut(&mut dyn Operation<()>)) {
        operate(self);
    }
    fn container(&mut self, id: Option<&iced::widget::Id>, bounds: Rectangle) {
        if id.is_some() {
            self.push_node("container", id, bounds, None);
        }
    }
    fn scrollable(
        &mut self,
        id: Option<&iced::widget::Id>,
        bounds: Rectangle,
        _content_bounds: Rectangle,
        _translation: Vector,
        _state: &mut dyn Scrollable,
    ) {
        self.push_node("scrollable", id, bounds, None);
    }
    fn focusable(&mut self, id: Option<&iced::widget::Id>, bounds: Rectangle, _state: &mut dyn Focusable) {
        self.push_node("focusable", id, bounds, None);
    }
    fn text_input(&mut self, id: Option<&iced::widget::Id>, bounds: Rectangle, _state: &mut dyn TextInput) {
        self.push_node("text_input", id, bounds, None);
    }
    fn text(&mut self, id: Option<&iced::widget::Id>, bounds: Rectangle, text: &str) {
        let trimmed = text.trim();
        if !trimmed.is_empty() {
            self.push_node("text", id, bounds, Some(trimmed.to_owned()));
        }
    }
}

pub fn run_headless_cli<A: HeadlessStudioApp>(cfg: &StudioLaunchArgs) -> Result<()> {
    if cfg.help {
        println!(
            "{} — QuickAgent External Native Iced Studio\n\
             Flags: --kernel-url URL --plugin-id ID --workspace PATH --file PATH --theme light|warm|dark\n\
             Headless: --headless | --headless-repl | --list-presets | --state PRESET | --size WxH | --scale F | --backend wgpu|tiny-skia | --out PNG | --crop x,y,w,h | --zoom N | --dump-tree | --script JSON",
            A::studio_name()
        );
        return Ok(());
    }
    if cfg.list_presets {
        println!("{}", serde_json::to_string_pretty(A::presets())?);
        return Ok(());
    }

    let rt = tokio::runtime::Builder::new_multi_thread()
        .enable_all()
        .build()
        .context("create tokio runtime for headless studio")?;

    rt.block_on(async move {
        let mut session = HeadlessSession::<A>::new(cfg).await?;
        if let Some(ref state_name) = cfg.state {
            session
                .exec_action(HeadlessAction::State {
                    name: state_name.clone(),
                })
                .await?;
        }

        if let Some(ref script_path) = cfg.script_path {
            let raw = std::fs::read_to_string(script_path)
                .with_context(|| format!("read script {script_path}"))?;
            let actions = parse_action_script(&raw)?;
            let mut results = Vec::with_capacity(actions.len());
            for action in actions {
                if matches!(action, HeadlessAction::Quit {}) {
                    break;
                }
                results.push(session.exec_action(action).await?);
            }
            println!(
                "{}",
                serde_json::to_string_pretty(&json!({
                    "ok": true,
                    "studio": A::studio_name(),
                    "backend": session.backend,
                    "size": [session.size.width, session.size.height],
                    "scale": session.scale,
                    "results": results,
                }))?
            );
            return Ok(());
        }

        if cfg.repl {
            return run_repl(&mut session).await;
        }

        let mut summary = json!({
            "ok": true,
            "studio": A::studio_name(),
            "backend": session.backend,
            "size": [session.size.width, session.size.height],
            "scale": session.scale,
        });
        if let Some(ref out) = cfg.out {
            summary["screenshot"] = session
                .exec_action(HeadlessAction::Screenshot {
                    out: out.clone(),
                    crop: cfg.crop,
                    zoom: (cfg.zoom > 1).then_some(cfg.zoom),
                })
                .await?;
        }
        if cfg.dump_tree {
            summary["tree"] = session
                .exec_action(HeadlessAction::DumpTree {
                    filter: cfg.tree_filter.clone(),
                    kind: None,
                })
                .await?;
        }
        if cfg.out.is_none() && !cfg.dump_tree {
            summary["info"] = session.exec_action(HeadlessAction::Info {}).await?;
        }
        println!("{}", serde_json::to_string_pretty(&summary)?);
        Ok(())
    })
}

async fn run_repl<A: HeadlessStudioApp>(session: &mut HeadlessSession<A>) -> Result<()> {
    {
        let mut stdout = std::io::stdout().lock();
        writeln!(
            stdout,
            "{}",
            json!({
                "ready": true,
                "studio": A::studio_name(),
                "backend": session.backend,
                "size": [session.size.width, session.size.height],
                "scale": session.scale,
            })
        )?;
        stdout.flush()?;
    }

    let stdin = std::io::stdin();
    for line in stdin.lock().lines() {
        let line = line?;
        let trimmed = line.trim();
        if trimmed.is_empty() {
            continue;
        }
        let resp = match serde_json::from_str::<HeadlessAction>(trimmed) {
            Ok(HeadlessAction::Quit {}) => {
                println!("{}", json!({ "ok": true, "op": "quit" }));
                break;
            }
            Ok(action) => match session.exec_action(action).await {
                Ok(val) => json!({ "ok": true, "result": val }),
                Err(err) => json!({ "ok": false, "error": format!("{err:#}") }),
            },
            Err(err) => json!({ "ok": false, "error": format!("invalid action JSON: {err}") }),
        };
        let mut stdout = std::io::stdout().lock();
        writeln!(stdout, "{resp}")?;
        stdout.flush()?;
    }
    Ok(())
}

struct HeadlessSession<A: HeadlessStudioApp> {
    app: A,
    renderer: iced::Renderer,
    ui_cache: Option<user_interface::Cache>,
    size: Size,
    scale: f32,
    cursor: mouse::Cursor,
    settle_ms: u64,
    backend: String,
}

impl<A: HeadlessStudioApp> HeadlessSession<A> {
    async fn new(cfg: &StudioLaunchArgs) -> Result<Self> {
        let backend_choice = cfg.backend.as_deref().unwrap_or("auto");
        let (renderer, backend_name) = create_headless_renderer(backend_choice).await?;
        let (app, boot_task) = A::boot_headless(cfg);
        let mut session = Self {
            app,
            renderer,
            ui_cache: Some(user_interface::Cache::new()),
            size: cfg.size,
            scale: cfg.scale.clamp(0.5, 4.0),
            cursor: mouse::Cursor::Available(Point::new(-1.0, -1.0)),
            settle_ms: cfg.settle_ms,
            backend: backend_name,
        };
        session.drive_task(boot_task, Duration::from_millis(cfg.settle_ms.max(40))).await;
        session.sync_ui_events(&[], Duration::ZERO).await;
        Ok(session)
    }

    async fn exec_action(&mut self, action: HeadlessAction) -> Result<Value> {
        match action {
            HeadlessAction::State { name } => {
                let task = self.app.apply_preset(&name);
                self.ui_cache = Some(user_interface::Cache::new());
                self.drive_task(task, Duration::from_millis(self.settle_ms.max(40))).await;
                self.sync_ui_events(&[], Duration::ZERO).await;
                Ok(json!({ "op": "state", "name": name }))
            }
            HeadlessAction::Theme { name } => {
                let tone = StudioTone::parse(&name);
                self.app.set_tone(tone);
                self.sync_ui_events(&[], Duration::ZERO).await;
                Ok(json!({ "op": "theme", "name": tone.as_str() }))
            }
            HeadlessAction::Resize { width, height } => {
                self.size = Size::new(width.clamp(320.0, 4096.0), height.clamp(240.0, 4096.0));
                self.sync_ui_events(&[], Duration::ZERO).await;
                Ok(json!({ "op": "resize", "size": [self.size.width, self.size.height] }))
            }
            HeadlessAction::Scale { factor } => {
                self.scale = factor.clamp(0.5, 4.0);
                self.sync_ui_events(&[], Duration::ZERO).await;
                Ok(json!({ "op": "scale", "scale": self.scale }))
            }
            HeadlessAction::Move { x, y } => {
                let pt = Point::new(x, y);
                self.cursor = mouse::Cursor::Available(pt);
                self.sync_ui_events(&[Event::Mouse(mouse::Event::CursorMoved { position: pt })], Duration::ZERO).await;
                Ok(json!({ "op": "move", "x": x, "y": y }))
            }
            HeadlessAction::Click { x, y, button } => {
                let btn = match button.as_deref() {
                    Some("right") => mouse::Button::Right,
                    Some("middle") => mouse::Button::Middle,
                    _ => mouse::Button::Left,
                };
                self.perform_click(Point::new(x, y), btn).await;
                Ok(json!({ "op": "click", "x": x, "y": y }))
            }
            HeadlessAction::ClickText { text, index, exact } => {
                let matches = self.find_text_nodes(&text, exact);
                let target = matches
                    .get(index)
                    .ok_or_else(|| anyhow!("click_text: `{text}` (index {index}) not found"))?;
                let pt = Point::new(target.cx, target.cy);
                self.perform_click(pt, mouse::Button::Left).await;
                Ok(json!({ "op": "click_text", "text": target.text, "x": pt.x, "y": pt.y }))
            }
            HeadlessAction::Scroll { x, y, dx, dy } => {
                let pt = Point::new(x, y);
                self.cursor = mouse::Cursor::Available(pt);
                self.sync_ui_events(
                    &[
                        Event::Mouse(mouse::Event::CursorMoved { position: pt }),
                        Event::Mouse(mouse::Event::WheelScrolled {
                            delta: mouse::ScrollDelta::Pixels { x: dx, y: dy },
                        }),
                    ],
                    Duration::from_millis(self.settle_ms),
                )
                .await;
                Ok(json!({ "op": "scroll", "x": x, "y": y, "dx": dx, "dy": dy }))
            }
            HeadlessAction::Type { text } => {
                let mut events = Vec::new();
                for ch in text.chars() {
                    let s = ch.to_string();
                    events.push(Event::Keyboard(keyboard::Event::KeyPressed {
                        key: Key::Character(s.clone().into()),
                        modified_key: Key::Character(s.clone().into()),
                        physical_key: keyboard::key::Physical::Unidentified(
                            keyboard::key::NativeCode::Unidentified,
                        ),
                        location: Location::Standard,
                        modifiers: Modifiers::empty(),
                        text: Some(s.into()),
                        repeat: false,
                    }));
                }
                self.sync_ui_events(&events, Duration::from_millis(self.settle_ms)).await;
                Ok(json!({ "op": "type", "len": text.chars().count() }))
            }
            HeadlessAction::Key { key, ctrl, shift, alt, logo } => {
                let mut mods = Modifiers::empty();
                if ctrl { mods.insert(Modifiers::CTRL); }
                if shift { mods.insert(Modifiers::SHIFT); }
                if alt { mods.insert(Modifiers::ALT); }
                if logo { mods.insert(Modifiers::LOGO); }
                let parsed = parse_key(&key);
                self.sync_ui_events(
                    &[
                        Event::Keyboard(keyboard::Event::KeyPressed {
                            key: parsed.clone(),
                            modified_key: parsed.clone(),
                            physical_key: keyboard::key::Physical::Unidentified(
                                keyboard::key::NativeCode::Unidentified,
                            ),
                            location: Location::Standard,
                            modifiers: mods,
                            text: None,
                            repeat: false,
                        }),
                        Event::Keyboard(keyboard::Event::KeyReleased {
                            key: parsed.clone(),
                            modified_key: parsed,
                            physical_key: keyboard::key::Physical::Unidentified(
                                keyboard::key::NativeCode::Unidentified,
                            ),
                            location: Location::Standard,
                            modifiers: mods,
                        }),
                    ],
                    Duration::from_millis(self.settle_ms),
                )
                .await;
                Ok(json!({ "op": "key", "key": key }))
            }
            HeadlessAction::Wait { ms } => {
                tokio::time::sleep(Duration::from_millis(ms.min(10_000))).await;
                self.sync_ui_events(&[], Duration::ZERO).await;
                Ok(json!({ "op": "wait", "ms": ms }))
            }
            HeadlessAction::DumpTree { filter, kind } => {
                let mut nodes = self.collect_tree();
                if let Some(ref k) = kind {
                    let k_low = k.to_ascii_lowercase();
                    nodes.retain(|n| n.kind == k_low);
                }
                if let Some(ref f) = filter {
                    let f_low = f.to_ascii_lowercase();
                    nodes.retain(|n| {
                        n.text.as_deref().is_some_and(|t| t.to_ascii_lowercase().contains(&f_low))
                            || n.id.as_deref().is_some_and(|id| id.to_ascii_lowercase().contains(&f_low))
                    });
                }
                Ok(json!({ "count": nodes.len(), "nodes": nodes }))
            }
            HeadlessAction::FindText { text, exact } => {
                let matches = self.find_text_nodes(&text, exact);
                Ok(json!({ "count": matches.len(), "matches": matches }))
            }
            HeadlessAction::Screenshot { out, crop, zoom } => {
                self.render_screenshot(&out, crop, zoom.unwrap_or(1).clamp(1, 8))
            }
            HeadlessAction::Info {} => {
                let mut info = self.app.info_json();
                if let Some(obj) = info.as_object_mut() {
                    obj.insert("backend".into(), json!(self.backend));
                    obj.insert("size".into(), json!([self.size.width, self.size.height]));
                    obj.insert("scale".into(), json!(self.scale));
                }
                Ok(info)
            }
            HeadlessAction::Quit {} => Ok(json!({ "op": "quit" })),
        }
    }

    async fn perform_click(&mut self, pt: Point, btn: mouse::Button) {
        self.cursor = mouse::Cursor::Available(pt);
        self.sync_ui_events(
            &[
                Event::Mouse(mouse::Event::CursorMoved { position: pt }),
                Event::Mouse(mouse::Event::ButtonPressed(btn)),
                Event::Mouse(mouse::Event::ButtonReleased(btn)),
            ],
            Duration::from_millis(self.settle_ms),
        )
        .await;
    }

    async fn sync_ui_events(&mut self, events: &[Event], settle: Duration) {
        let mut messages = Vec::new();
        let mut clipboard = iced::advanced::clipboard::Null;
        {
            let cache = self.ui_cache.take().unwrap_or_default();
            let mut ui = UserInterface::build(self.app.view(), self.size, cache, &mut self.renderer);
            let (_state, _statuses) = ui.update(
                events,
                self.cursor,
                &mut self.renderer,
                &mut clipboard,
                &mut messages,
            );
            self.ui_cache = Some(ui.into_cache());
        }
        let mut pending = VecDeque::from(messages);
        while let Some(msg) = pending.pop_front() {
            let task = self.app.update(msg);
            self.drive_task(task, settle).await;
        }
    }

    async fn drive_task(&mut self, task: Task<A::Message>, budget: Duration) {
        let Some(stream) = iced_runtime::task::into_stream(task) else {
            return;
        };
        let mut stream = std::pin::pin!(stream);
        let mut follow_ups = VecDeque::new();
        let deadline = tokio::time::Instant::now() + budget.max(Duration::from_millis(30));
        loop {
            let rem = deadline.saturating_duration_since(tokio::time::Instant::now());
            if rem.is_zero() {
                break;
            }
            match tokio::time::timeout(rem, stream.next()).await {
                Ok(Some(Action::Output(msg))) => follow_ups.push_back(msg),
                Ok(Some(Action::Widget(mut op))) => {
                    let cache = self.ui_cache.take().unwrap_or_default();
                    let mut ui = UserInterface::build(self.app.view(), self.size, cache, &mut self.renderer);
                    ui.operate(&self.renderer, op.as_mut());
                    self.ui_cache = Some(ui.into_cache());
                }
                Ok(Some(_)) => {}
                Ok(None) | Err(_) => break,
            }
        }
        while let Some(msg) = follow_ups.pop_front() {
            let next_task = self.app.update(msg);
            if let Some(mut next_stream) = iced_runtime::task::into_stream(next_task).map(Box::pin) {
                let quick = tokio::time::Instant::now() + Duration::from_millis(40);
                while let Ok(Some(action)) =
                    tokio::time::timeout(quick.saturating_duration_since(tokio::time::Instant::now()), next_stream.next()).await
                {
                    if let Action::Output(m) = action {
                        follow_ups.push_back(m);
                    }
                }
            }
        }
    }

    fn collect_tree(&mut self) -> Vec<TreeNode> {
        let mut collector = TreeCollector::new();
        let cache = self.ui_cache.take().unwrap_or_default();
        let mut ui = UserInterface::build(self.app.view(), self.size, cache, &mut self.renderer);
        ui.operate(&self.renderer, &mut collector);
        self.ui_cache = Some(ui.into_cache());
        collector.nodes
    }

    fn find_text_nodes(&mut self, needle: &str, exact: bool) -> Vec<TreeNode> {
        let low = needle.to_ascii_lowercase();
        self.collect_tree()
            .into_iter()
            .filter(|n| {
                n.text.as_deref().is_some_and(|t| {
                    if exact {
                        t == needle
                    } else {
                        t.to_ascii_lowercase().contains(&low)
                    }
                })
            })
            .collect()
    }

    fn render_screenshot(&mut self, out_path: &str, crop: Option<[f32; 4]>, zoom: u32) -> Result<Value> {
        let theme = self.app.theme();
        let bg = self.app.tone().palette().bg_canvas;
        let physical = Size::new(
            (self.size.width * self.scale).round().max(1.0) as u32,
            (self.size.height * self.scale).round().max(1.0) as u32,
        );
        let cache = self.ui_cache.take().unwrap_or_default();
        let mut ui = UserInterface::build(self.app.view(), self.size, cache, &mut self.renderer);
        let style = iced::advanced::renderer::Style {
            text_color: self.app.tone().palette().ink_1,
        };
        ui.draw(&mut self.renderer, &theme, &style, self.cursor);
        self.ui_cache = Some(ui.into_cache());

        let rgba = self.renderer.screenshot(physical, self.scale, bg);
        let (final_rgba, out_w, out_h) = apply_crop_and_zoom(&rgba, physical.width, physical.height, self.scale, crop, zoom)?;

        let path = Path::new(out_path);
        if let Some(parent) = path.parent()
            && !parent.as_os_str().is_empty()
        {
            std::fs::create_dir_all(parent)?;
        }
        let mut file = std::fs::File::create(path)
            .with_context(|| format!("create screenshot file {out_path}"))?;
        let mut encoder = png::Encoder::new(&mut file, out_w, out_h);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header()?;
        writer.write_image_data(&final_rgba)?;
        writer.finish()?;

        let bytes = std::fs::metadata(path).map(|m| m.len()).unwrap_or(0);
        Ok(json!({
            "op": "screenshot",
            "out": out_path,
            "backend": self.backend,
            "pixel_width": out_w,
            "pixel_height": out_h,
            "scale": self.scale,
            "bytes": bytes,
        }))
    }
}

async fn create_headless_renderer(choice: &str) -> Result<(iced::Renderer, String)> {
    let default_font = crate::theme::ui_font();
    let default_text_size = Pixels(13.0);
    let prefer_software = matches!(choice, "tiny-skia" | "tiny_skia" | "software" | "cpu");
    if !prefer_software {
        if let Some(r) = iced::Renderer::new(default_font, default_text_size, Some("wgpu")).await {
            let name = r.name();
            return Ok((r, name));
        }
    }
    let r = iced::Renderer::new(default_font, default_text_size, Some("tiny-skia"))
        .await
        .ok_or_else(|| anyhow!("failed to initialize headless iced renderer (wgpu & tiny-skia)"))?;
    let name = r.name();
    Ok((r, name))
}

pub fn apply_crop_and_zoom(
    rgba: &[u8],
    width: u32,
    height: u32,
    scale: f32,
    crop: Option<[f32; 4]>,
    zoom: u32,
) -> Result<(Vec<u8>, u32, u32)> {
    let (cx, cy, cw, ch) = match crop {
        Some([x, y, w, h]) => {
            let px = ((x * scale).round().max(0.0) as u32).min(width.saturating_sub(1));
            let py = ((y * scale).round().max(0.0) as u32).min(height.saturating_sub(1));
            let pw = ((w * scale).round().max(1.0) as u32).min(width.saturating_sub(px));
            let ph = ((h * scale).round().max(1.0) as u32).min(height.saturating_sub(py));
            (px, py, pw.max(1), ph.max(1))
        }
        None => (0, 0, width, height),
    };
    let z = zoom.clamp(1, 8);
    let out_w = cw * z;
    let out_h = ch * z;
    let mut out = vec![0u8; (out_w as usize) * (out_h as usize) * 4];
    for sy in 0..ch {
        for sx in 0..cw {
            let src_idx = (((cy + sy) * width + (cx + sx)) as usize) * 4;
            let px = &rgba[src_idx..src_idx + 4];
            for zy in 0..z {
                for zx in 0..z {
                    let dst_idx = (((sy * z + zy) * out_w + (sx * z + zx)) as usize) * 4;
                    out[dst_idx..dst_idx + 4].copy_from_slice(px);
                }
            }
        }
    }
    Ok((out, out_w, out_h))
}

fn parse_action_script(raw: &str) -> Result<Vec<HeadlessAction>> {
    let trimmed = raw.trim();
    if trimmed.starts_with('[') {
        Ok(serde_json::from_str(trimmed)?)
    } else {
        let mut actions = Vec::new();
        for line in trimmed.lines() {
            let l = line.trim();
            if !l.is_empty() {
                actions.push(serde_json::from_str(l)?);
            }
        }
        Ok(actions)
    }
}

fn parse_key(name: &str) -> Key {
    match name.to_ascii_lowercase().as_str() {
        "enter" | "return" => Key::Named(Named::Enter),
        "escape" | "esc" => Key::Named(Named::Escape),
        "tab" => Key::Named(Named::Tab),
        "backspace" => Key::Named(Named::Backspace),
        "delete" => Key::Named(Named::Delete),
        "up" | "arrowup" => Key::Named(Named::ArrowUp),
        "down" | "arrowdown" => Key::Named(Named::ArrowDown),
        "left" | "arrowleft" => Key::Named(Named::ArrowLeft),
        "right" | "arrowright" => Key::Named(Named::ArrowRight),
        "pageup" => Key::Named(Named::PageUp),
        "pagedown" => Key::Named(Named::PageDown),
        "home" => Key::Named(Named::Home),
        "end" => Key::Named(Named::End),
        "space" => Key::Named(Named::Space),
        other => Key::Character(other.into()),
    }
}
