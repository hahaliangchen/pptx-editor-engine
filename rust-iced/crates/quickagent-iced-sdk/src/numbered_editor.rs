//! Sticky-gutter numbered editor widget shared across Markdown / SQL / Code studios.

use crate::theme::{Palette, mono_font};
use iced::advanced::{
    Clipboard, Layout, Shell, Widget, layout, overlay, renderer,
    text::{self, Renderer as _},
    widget::{Operation, Tree},
};
use iced::{
    Color, Element, Event, Length, Pixels, Point, Rectangle, Renderer, Size, Theme, Vector,
    alignment, mouse,
};
use std::cell::Cell;

pub const LINE_HEIGHT: f32 = 20.0;
pub const INSET: f32 = 10.0;

pub fn gutter_width(lines: usize) -> f32 {
    24.0 + (lines.max(99).ilog10() + 1) as f32 * 7.5
}

pub fn syntax_settings(token: &str, dark: bool) -> iced_highlighter::Settings {
    iced_highlighter::Settings {
        theme: if dark {
            iced_highlighter::Theme::Base16Mocha
        } else {
            iced_highlighter::Theme::InspiredGitHub
        },
        token: token.to_owned(),
    }
}

pub fn syntax_format(
    highlight: &iced_highlighter::Highlight,
    _theme: &Theme,
) -> iced::advanced::text::highlighter::Format<iced::Font> {
    iced::advanced::text::highlighter::Format {
        color: highlight.color(),
        font: Some(mono_font()),
    }
}

pub struct NumberedEditor<'a, Message> {
    pub editor: Element<'a, Message>,
    pub count: usize,
    pub marked: Option<(usize, usize)>,
    pub viewport: &'a Cell<Option<Rectangle>>,
    pub palette: Palette,
}

impl<'a, Message: 'a> NumberedEditor<'a, Message> {
    pub fn into_element(self) -> Element<'a, Message> {
        Element::new(self)
    }
}

impl<Message> Widget<Message, Theme, Renderer> for NumberedEditor<'_, Message> {
    fn size(&self) -> Size<Length> {
        self.editor.as_widget().size()
    }

    fn children(&self) -> Vec<Tree> {
        vec![Tree::new(self.editor.as_widget())]
    }

    fn diff(&self, tree: &mut Tree) {
        tree.diff_children(std::slice::from_ref(&self.editor));
    }

    fn layout(
        &mut self,
        tree: &mut Tree,
        renderer: &Renderer,
        limits: &layout::Limits,
    ) -> layout::Node {
        self.editor
            .as_widget_mut()
            .layout(&mut tree.children[0], renderer, limits)
    }

    fn operate(
        &mut self,
        tree: &mut Tree,
        layout: Layout<'_>,
        renderer: &Renderer,
        op: &mut dyn Operation,
    ) {
        self.editor
            .as_widget_mut()
            .operate(&mut tree.children[0], layout, renderer, op);
    }

    fn update(
        &mut self,
        tree: &mut Tree,
        event: &Event,
        layout: Layout<'_>,
        cursor: mouse::Cursor,
        renderer: &Renderer,
        clipboard: &mut dyn Clipboard,
        shell: &mut Shell<'_, Message>,
        viewport: &Rectangle,
    ) {
        if !matches!(event, Event::Mouse(mouse::Event::WheelScrolled { .. })) {
            self.editor.as_widget_mut().update(
                &mut tree.children[0],
                event,
                layout,
                cursor,
                renderer,
                clipboard,
                shell,
                viewport,
            );
        }
    }

    fn mouse_interaction(
        &self,
        tree: &Tree,
        layout: Layout<'_>,
        cursor: mouse::Cursor,
        viewport: &Rectangle,
        renderer: &Renderer,
    ) -> mouse::Interaction {
        self.editor.as_widget().mouse_interaction(
            &tree.children[0],
            layout,
            cursor,
            viewport,
            renderer,
        )
    }

    fn overlay<'a>(
        &'a mut self,
        tree: &'a mut Tree,
        layout: Layout<'a>,
        renderer: &Renderer,
        viewport: &Rectangle,
        translation: Vector,
    ) -> Option<overlay::Element<'a, Message, Theme, Renderer>> {
        self.editor.as_widget_mut().overlay(
            &mut tree.children[0],
            layout,
            renderer,
            viewport,
            translation,
        )
    }

    fn draw(
        &self,
        tree: &Tree,
        renderer: &mut Renderer,
        theme: &Theme,
        style: &renderer::Style,
        layout: Layout<'_>,
        cursor: mouse::Cursor,
        viewport: &Rectangle,
    ) {
        use iced::advanced::Renderer as _;
        let bounds = layout.bounds();
        let Some(visible) = bounds.intersection(viewport) else {
            return;
        };
        self.viewport.set(Some(Rectangle {
            x: visible.x - bounds.x,
            y: visible.y - bounds.y,
            width: viewport.width,
            height: viewport.height,
        }));
        let p = self.palette;
        let gutter = gutter_width(self.count);
        let top = bounds.y + INSET;
        let start = (((visible.y - top) / LINE_HEIGHT).floor().max(0.0)) as usize;
        let end = (((visible.y + visible.height - top) / LINE_HEIGHT)
            .ceil()
            .max(0.0)) as usize;
        let visible_lines = start..end.min(self.count);
        let marked = |i| {
            self.marked
                .is_some_and(|(first, last)| (first..=last).contains(&(i + 1)))
        };
        let line_top = |i| top + i as f32 * LINE_HEIGHT;
        let fill = |renderer: &mut Renderer, x, y, width, height, color: Color| {
            renderer.fill_quad(
                renderer::Quad {
                    bounds: Rectangle {
                        x,
                        y,
                        width,
                        height,
                    },
                    ..renderer::Quad::default()
                },
                color,
            );
        };

        for i in visible_lines.clone().filter(|&i| marked(i)) {
            fill(
                renderer,
                visible.x,
                line_top(i),
                visible.width,
                LINE_HEIGHT,
                p.brand_soft,
            );
        }

        self.editor.as_widget().draw(
            &tree.children[0],
            renderer,
            theme,
            style,
            layout,
            cursor,
            viewport,
        );

        // Sticky left gutter painted over horizontally scrolled text
        fill(
            renderer,
            visible.x,
            visible.y,
            gutter,
            visible.height,
            p.bg_panel,
        );
        fill(
            renderer,
            visible.x + gutter - 1.0,
            visible.y,
            1.0,
            visible.height,
            p.border,
        );
        for i in visible_lines {
            let y = line_top(i);
            if marked(i) {
                fill(renderer, visible.x, y, gutter, LINE_HEIGHT, p.brand_soft);
                fill(renderer, visible.x, y, 2.5, LINE_HEIGHT, p.brand);
            }
            renderer.fill_text(
                text::Text {
                    content: (i + 1).to_string(),
                    bounds: Size::new(gutter - 10.0, LINE_HEIGHT),
                    size: Pixels(11.0),
                    line_height: text::LineHeight::Absolute(Pixels(LINE_HEIGHT)),
                    font: mono_font(),
                    align_x: text::Alignment::Right,
                    align_y: alignment::Vertical::Top,
                    shaping: text::Shaping::Basic,
                    wrapping: text::Wrapping::None,
                },
                Point::new(visible.x + gutter - 10.0, y),
                if marked(i) { p.brand_deep } else { p.ink_3 },
                visible,
            );
        }
    }
}
