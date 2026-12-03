//! Pure-Paper design tokens shared across all external QuickAgent Iced studios.

use iced::widget::{button, container, scrollable, text_editor, text_input};
use iced::{Background, Border, Color, Element, Font, Padding, Shadow, Theme, Vector, font};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum StudioTone {
    #[default]
    PureWhite,
    WarmPaper,
    Dark,
}

impl StudioTone {
    pub fn parse(raw: &str) -> Self {
        match raw.trim().to_ascii_lowercase().as_str() {
            "dark" | "night" => Self::Dark,
            "warm" | "warm_paper" | "paper" => Self::WarmPaper,
            _ => Self::PureWhite,
        }
    }

    pub fn as_str(self) -> &'static str {
        match self {
            Self::PureWhite => "pure_white",
            Self::WarmPaper => "warm_paper",
            Self::Dark => "dark",
        }
    }

    pub fn next(self) -> Self {
        match self {
            Self::PureWhite => Self::WarmPaper,
            Self::WarmPaper => Self::Dark,
            Self::Dark => Self::PureWhite,
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            Self::PureWhite => "纯白",
            Self::WarmPaper => "暖纸",
            Self::Dark => "暗色",
        }
    }

    pub fn is_dark(self) -> bool {
        matches!(self, Self::Dark)
    }

    pub fn iced_theme(self) -> Theme {
        if self.is_dark() {
            Theme::Dark
        } else {
            Theme::Light
        }
    }

    pub fn palette(self) -> Palette {
        match self {
            Self::PureWhite => Palette {
                is_dark: false,
                bg_canvas: Color::from_rgb8(255, 255, 255),
                bg_panel: Color::from_rgb8(248, 250, 249),
                bg_card: Color::from_rgb8(255, 255, 255),
                bg_subtle: Color::from_rgb8(241, 245, 243),
                bg_hover: Color::from_rgb8(233, 240, 237),
                border: Color::from_rgb8(226, 232, 229),
                border_strong: Color::from_rgb8(201, 212, 207),
                ink_1: Color::from_rgb8(22, 28, 25),
                ink_2: Color::from_rgb8(76, 89, 83),
                ink_3: Color::from_rgb8(130, 144, 137),
                brand: Color::from_rgb8(43, 158, 112),
                brand_deep: Color::from_rgb8(28, 122, 85),
                brand_soft: Color::from_rgb8(232, 247, 240),
                brand_mist: Color::from_rgb8(242, 250, 246),
                ochre: Color::from_rgb8(194, 126, 26),
                ochre_soft: Color::from_rgb8(253, 246, 232),
                coral: Color::from_rgb8(212, 74, 68),
                coral_soft: Color::from_rgb8(253, 238, 237),
            },
            Self::WarmPaper => Palette {
                is_dark: false,
                bg_canvas: Color::from_rgb8(250, 248, 244),
                bg_panel: Color::from_rgb8(244, 241, 234),
                bg_card: Color::from_rgb8(253, 252, 249),
                bg_subtle: Color::from_rgb8(238, 234, 226),
                bg_hover: Color::from_rgb8(230, 225, 215),
                border: Color::from_rgb8(222, 216, 206),
                border_strong: Color::from_rgb8(198, 190, 178),
                ink_1: Color::from_rgb8(32, 29, 24),
                ink_2: Color::from_rgb8(88, 82, 73),
                ink_3: Color::from_rgb8(140, 132, 120),
                brand: Color::from_rgb8(43, 152, 108),
                brand_deep: Color::from_rgb8(28, 118, 82),
                brand_soft: Color::from_rgb8(230, 244, 236),
                brand_mist: Color::from_rgb8(241, 248, 244),
                ochre: Color::from_rgb8(186, 120, 24),
                ochre_soft: Color::from_rgb8(250, 241, 224),
                coral: Color::from_rgb8(206, 72, 66),
                coral_soft: Color::from_rgb8(251, 234, 233),
            },
            Self::Dark => Palette {
                is_dark: true,
                bg_canvas: Color::from_rgb8(22, 25, 24),
                bg_panel: Color::from_rgb8(28, 32, 30),
                bg_card: Color::from_rgb8(34, 39, 37),
                bg_subtle: Color::from_rgb8(42, 48, 45),
                bg_hover: Color::from_rgb8(51, 59, 55),
                border: Color::from_rgb8(54, 62, 58),
                border_strong: Color::from_rgb8(72, 84, 78),
                ink_1: Color::from_rgb8(236, 241, 238),
                ink_2: Color::from_rgb8(176, 188, 182),
                ink_3: Color::from_rgb8(122, 134, 128),
                brand: Color::from_rgb8(58, 191, 137),
                brand_deep: Color::from_rgb8(102, 219, 170),
                brand_soft: Color::from_rgb8(27, 64, 50),
                brand_mist: Color::from_rgb8(24, 48, 39),
                ochre: Color::from_rgb8(236, 174, 76),
                ochre_soft: Color::from_rgb8(64, 48, 22),
                coral: Color::from_rgb8(238, 112, 106),
                coral_soft: Color::from_rgb8(68, 32, 30),
            },
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub struct Palette {
    pub is_dark: bool,
    pub bg_canvas: Color,
    pub bg_panel: Color,
    pub bg_card: Color,
    pub bg_subtle: Color,
    pub bg_hover: Color,
    pub border: Color,
    pub border_strong: Color,
    pub ink_1: Color,
    pub ink_2: Color,
    pub ink_3: Color,
    pub brand: Color,
    pub brand_deep: Color,
    pub brand_soft: Color,
    pub brand_mist: Color,
    pub ochre: Color,
    pub ochre_soft: Color,
    pub coral: Color,
    pub coral_soft: Color,
}

pub fn ui_font() -> Font {
    Font::DEFAULT
}

pub fn semibold_font() -> Font {
    Font {
        weight: font::Weight::Semibold,
        ..Font::DEFAULT
    }
}

pub fn bold_font() -> Font {
    Font {
        weight: font::Weight::Bold,
        ..Font::DEFAULT
    }
}

pub fn mono_font() -> Font {
    Font::MONOSPACE
}

pub fn flat_surface(bg: Color, radius: f32) -> container::Style {
    container::Style {
        background: Some(Background::Color(bg)),
        border: Border {
            color: Color::TRANSPARENT,
            width: 0.0,
            radius: radius.into(),
        },
        shadow: Shadow::default(),
        text_color: None,
        snap: true,
    }
}

pub fn bordered_card(bg: Color, border: Color, radius: f32) -> container::Style {
    container::Style {
        background: Some(Background::Color(bg)),
        border: Border {
            color: border,
            width: 1.0,
            radius: radius.into(),
        },
        shadow: Shadow {
            color: Color::from_rgba(0.0, 0.0, 0.0, 0.04),
            offset: Vector::new(0.0, 1.0),
            blur_radius: 4.0,
        },
        text_color: None,
        snap: true,
    }
}

pub fn pill_button(
    bg: Color,
    hover: Color,
    fg: Color,
    radius: f32,
) -> impl Fn(&Theme, button::Status) -> button::Style {
    move |_theme, status| {
        let background = match status {
            button::Status::Hovered | button::Status::Pressed => hover,
            _ => bg,
        };
        button::Style {
            background: Some(Background::Color(background)),
            text_color: fg,
            border: Border {
                color: Color::TRANSPARENT,
                width: 0.0,
                radius: radius.into(),
            },
            shadow: Shadow::default(),
            snap: true,
        }
    }
}

pub fn primary_button(p: Palette) -> impl Fn(&Theme, button::Status) -> button::Style {
    move |_theme, status| {
        let bg = match status {
            button::Status::Hovered | button::Status::Pressed => p.brand_deep,
            _ => p.brand,
        };
        let fg = if p.is_dark {
            Color::from_rgb8(14, 24, 20)
        } else {
            Color::WHITE
        };
        button::Style {
            background: Some(Background::Color(bg)),
            text_color: fg,
            border: Border {
                color: Color::TRANSPARENT,
                width: 0.0,
                radius: 8.0.into(),
            },
            shadow: Shadow::default(),
            snap: true,
        }
    }
}

pub fn studio_input_style(p: Palette) -> impl Fn(&Theme, text_input::Status) -> text_input::Style {
    move |_theme, status| {
        let border_color = match status {
            text_input::Status::Focused { .. } => p.brand,
            text_input::Status::Hovered => p.border_strong,
            _ => p.border,
        };
        text_input::Style {
            background: Background::Color(p.bg_card),
            border: Border {
                color: border_color,
                width: 1.0,
                radius: 8.0.into(),
            },
            icon: p.ink_3,
            placeholder: p.ink_3,
            value: p.ink_1,
            selection: p.brand_soft,
        }
    }
}

pub fn studio_editor_style(
    p: Palette,
) -> impl Fn(&Theme, text_editor::Status) -> text_editor::Style {
    move |_theme, _status| text_editor::Style {
        background: Background::Color(Color::TRANSPARENT),
        border: Border {
            color: Color::TRANSPARENT,
            width: 0.0,
            radius: 0.0.into(),
        },
        placeholder: p.ink_3,
        value: p.ink_1,
        selection: p.brand_soft,
    }
}

pub fn studio_scroll<'a, Message: 'a>(
    content: impl Into<Element<'a, Message>>,
    p: Palette,
) -> scrollable::Scrollable<'a, Message> {
    scrollable(content)
        .direction(scrollable::Direction::Vertical(
            scrollable::Scrollbar::new().width(6).scroller_width(6),
        ))
        .style(move |_theme, status| {
            let scroller_color = match status {
                scrollable::Status::Hovered { .. } | scrollable::Status::Dragged { .. } => {
                    p.border_strong
                }
                _ => p.border,
            };
            let rail = scrollable::Rail {
                background: None,
                border: Border::default(),
                scroller: scrollable::Scroller {
                    background: Background::Color(scroller_color),
                    border: Border {
                        radius: 4.0.into(),
                        ..Border::default()
                    },
                },
            };
            scrollable::Style {
                container: container::Style::default(),
                vertical_rail: rail,
                horizontal_rail: rail,
                gap: None,
                auto_scroll: scrollable::AutoScroll {
                    background: Background::Color(p.bg_panel),
                    border: Border::default(),
                    shadow: Shadow::default(),
                    icon: p.ink_2,
                },
            }
        })
}

pub fn divider_h<'a, Message: 'a>(p: Palette) -> Element<'a, Message> {
    container(iced::widget::space::horizontal())
        .width(iced::Length::Fill)
        .height(iced::Length::Fixed(1.0))
        .style(move |_| flat_surface(p.border, 0.0))
        .into()
}

pub fn divider_v<'a, Message: 'a>(p: Palette) -> Element<'a, Message> {
    container(iced::widget::space::vertical())
        .width(iced::Length::Fixed(1.0))
        .height(iced::Length::Fill)
        .style(move |_| flat_surface(p.border, 0.0))
        .into()
}

pub fn badge<'a, Message: 'a>(
    label: impl Into<String>,
    bg: Color,
    fg: Color,
) -> Element<'a, Message> {
    container(
        iced::widget::text(label.into())
            .size(10.5)
            .font(semibold_font())
            .shaping(iced::widget::text::Shaping::Advanced)
            .color(fg),
    )
    .padding(Padding::from([2, 8]))
    .style(move |_| flat_surface(bg, 999.0))
    .into()
}
