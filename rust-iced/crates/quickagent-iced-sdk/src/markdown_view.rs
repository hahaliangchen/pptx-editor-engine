//! Native Iced Markdown renderer and H1-H6 outline extractor.

use crate::theme::{Palette, bold_font, bordered_card, divider_h, flat_surface, mono_font, semibold_font, ui_font};
use iced::widget::{column, container, row, text};
use iced::{Alignment, Element, Length, Padding};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OutlineHeading {
    pub level: u8,
    pub line: usize, // 1-based line number
    pub title: String,
}

/// Extract Markdown headings (skipping fenced code blocks) for outline navigation.
pub fn extract_outline(source: &str) -> Vec<OutlineHeading> {
    let mut out = Vec::new();
    let mut in_fence = false;
    for (idx, raw) in source.lines().enumerate() {
        let trimmed = raw.trim();
        if trimmed.starts_with("```") || trimmed.starts_with("~~~") {
            in_fence = !in_fence;
            continue;
        }
        if in_fence {
            continue;
        }
        let hashes = trimmed.bytes().take_while(|&b| b == b'#').count();
        if (1..=6).contains(&hashes) {
            let rest = &trimmed[hashes..];
            if rest.starts_with(' ') || rest.starts_with('\t') {
                let title = rest.trim().trim_end_matches('#').trim();
                if !title.is_empty() {
                    out.push(OutlineHeading {
                        level: hashes as u8,
                        line: idx + 1,
                        title: title.to_owned(),
                    });
                }
            }
        }
    }
    out
}

#[derive(Debug)]
enum MdBlock {
    Heading(u8, String),
    Paragraph(String),
    CodeFence { lang: String, code: String },
    Quote(String),
    ListItem { bullet: String, text: String },
    Table { headers: Vec<String>, rows: Vec<Vec<String>> },
    Rule,
}

fn parse_blocks(source: &str) -> Vec<MdBlock> {
    let lines: Vec<&str> = source.lines().collect();
    let mut blocks = Vec::new();
    let mut i = 0;

    while i < lines.len() {
        let raw = lines[i];
        let trimmed = raw.trim();
        if trimmed.is_empty() {
            i += 1;
            continue;
        }

        // Fenced code block
        if trimmed.starts_with("```") || trimmed.starts_with("~~~") {
            let fence = &trimmed[..3];
            let lang = trimmed[3..].trim().to_owned();
            i += 1;
            let mut code_lines = Vec::new();
            while i < lines.len() && !lines[i].trim().starts_with(fence) {
                code_lines.push(lines[i]);
                i += 1;
            }
            if i < lines.len() {
                i += 1;
            }
            blocks.push(MdBlock::CodeFence {
                lang,
                code: code_lines.join("\n"),
            });
            continue;
        }

        // Horizontal rule
        if matches!(trimmed, "---" | "***" | "___")
            || (trimmed.len() >= 3
                && (trimmed.chars().all(|c| c == '-' || c == ' ')
                    || trimmed.chars().all(|c| c == '*' || c == ' ')))
        {
            blocks.push(MdBlock::Rule);
            i += 1;
            continue;
        }

        // Heading
        let hashes = trimmed.bytes().take_while(|&b| b == b'#').count();
        if (1..=6).contains(&hashes) && trimmed[hashes..].starts_with(' ') {
            let title = trimmed[hashes..].trim().trim_end_matches('#').trim();
            blocks.push(MdBlock::Heading(hashes as u8, title.to_owned()));
            i += 1;
            continue;
        }

        // GFM Table
        if trimmed.contains('|')
            && i + 1 < lines.len()
            && is_table_separator(lines[i + 1].trim())
        {
            let headers = split_table_row(trimmed);
            i += 2;
            let mut rows = Vec::new();
            while i < lines.len() && lines[i].trim().contains('|') && !lines[i].trim().is_empty() {
                rows.push(split_table_row(lines[i].trim()));
                i += 1;
            }
            blocks.push(MdBlock::Table { headers, rows });
            continue;
        }

        // Blockquote
        if let Some(rest) = trimmed.strip_prefix('>') {
            let mut q = vec![rest.trim().to_owned()];
            i += 1;
            while i < lines.len() {
                if let Some(next_q) = lines[i].trim().strip_prefix('>') {
                    q.push(next_q.trim().to_owned());
                    i += 1;
                } else {
                    break;
                }
            }
            blocks.push(MdBlock::Quote(clean_inline(&q.join("\n"))));
            continue;
        }

        // Unordered or ordered list item
        if let Some(rest) = trimmed
            .strip_prefix("- ")
            .or_else(|| trimmed.strip_prefix("* "))
            .or_else(|| trimmed.strip_prefix("+ "))
        {
            blocks.push(MdBlock::ListItem {
                bullet: "•".to_owned(),
                text: clean_inline(rest),
            });
            i += 1;
            continue;
        }
        if let Some((num, rest)) = parse_ordered_prefix(trimmed) {
            blocks.push(MdBlock::ListItem {
                bullet: format!("{num}."),
                text: clean_inline(rest),
            });
            i += 1;
            continue;
        }

        // Paragraph
        let mut para = vec![trimmed];
        i += 1;
        while i < lines.len() {
            let t = lines[i].trim();
            if t.is_empty()
                || t.starts_with('#')
                || t.starts_with("```")
                || t.starts_with("~~~")
                || t.starts_with('>')
                || t.starts_with("- ")
                || t.starts_with("* ")
                || parse_ordered_prefix(t).is_some()
            {
                break;
            }
            para.push(t);
            i += 1;
        }
        blocks.push(MdBlock::Paragraph(clean_inline(&para.join(" "))));
    }
    blocks
}

fn is_table_separator(line: &str) -> bool {
    let trimmed = line.trim().trim_matches('|');
    !trimmed.is_empty()
        && trimmed.split('|').all(|cell| {
            let c = cell.trim();
            !c.is_empty() && c.chars().all(|ch| matches!(ch, '-' | ':'))
        })
}

fn split_table_row(line: &str) -> Vec<String> {
    line.trim()
        .trim_matches('|')
        .split('|')
        .map(|cell| clean_inline(cell.trim()))
        .collect()
}

fn parse_ordered_prefix(line: &str) -> Option<(&str, &str)> {
    let dot = line.find(". ")?;
    let num = &line[..dot];
    if !num.is_empty() && num.bytes().all(|b| b.is_ascii_digit()) {
        Some((num, &line[dot + 2..]))
    } else {
        None
    }
}

fn clean_inline(raw: &str) -> String {
    // Strip markdown bold/code markers lightly for clean plain-text presentation
    raw.replace("**", "").replace("__", "").replace('`', "")
}

pub fn render_markdown<'a, Message: 'a>(source: &str, p: Palette) -> Element<'a, Message> {
    let blocks = parse_blocks(source);
    let mut col = column![].spacing(10).width(Length::Fill);

    if blocks.is_empty() {
        return container(
            text("空文档 — 在左侧输入 Markdown 内容即可实时预览")
                .size(13.0)
                .shaping(text::Shaping::Advanced)
                .color(p.ink_3),
        )
        .padding(20)
        .into();
    }

    for block in blocks {
        match block {
            MdBlock::Heading(level, title) => {
                let (size, top_pad) = match level {
                    1 => (22.0, 6.0),
                    2 => (18.0, 8.0),
                    3 => (15.5, 6.0),
                    4 => (14.0, 4.0),
                    _ => (13.0, 2.0),
                };
                let mut hcol = column![
                    text(title)
                        .size(size)
                        .font(if level <= 2 { bold_font() } else { semibold_font() })
                        .shaping(text::Shaping::Advanced)
                        .color(p.ink_1)
                ]
                .spacing(4);
                if level <= 2 {
                    hcol = hcol.push(divider_h(p));
                }
                col = col.push(container(hcol).padding(Padding {
                    top: top_pad,
                    right: 0.0,
                    bottom: 2.0,
                    left: 0.0,
                }));
            }
            MdBlock::Paragraph(body) => {
                col = col.push(
                    text(body)
                        .size(13.5)
                        .line_height(1.55)
                        .font(ui_font())
                        .shaping(text::Shaping::Advanced)
                        .color(p.ink_1),
                );
            }
            MdBlock::CodeFence { lang, code } => {
                let mut box_col = column![].spacing(6);
                if !lang.is_empty() {
                    box_col = box_col.push(
                        text(lang)
                            .size(10.5)
                            .font(semibold_font())
                            .color(p.brand_deep),
                    );
                }
                box_col = box_col.push(
                    text(code)
                        .size(12.0)
                        .line_height(1.45)
                        .font(mono_font())
                        .shaping(text::Shaping::Advanced)
                        .color(p.ink_1),
                );
                col = col.push(
                    container(box_col)
                        .width(Length::Fill)
                        .padding(Padding::from([10, 14]))
                        .style(move |_| bordered_card(p.bg_subtle, p.border, 10.0)),
                );
            }
            MdBlock::Quote(q) => {
                let bar = container(iced::widget::space::vertical())
                    .width(Length::Fixed(3.0))
                    .height(Length::Fill)
                    .style(move |_| flat_surface(p.brand, 2.0));
                let qrow = row![
                    bar,
                    text(q)
                        .size(13.0)
                        .line_height(1.5)
                        .shaping(text::Shaping::Advanced)
                        .color(p.ink_2)
                ]
                .spacing(10);
                col = col.push(
                    container(qrow)
                        .width(Length::Fill)
                        .padding(Padding::from([8, 12]))
                        .style(move |_| flat_surface(p.brand_mist, 8.0)),
                );
            }
            MdBlock::ListItem { bullet, text: item } => {
                col = col.push(
                    row![
                        text(bullet)
                            .size(13.0)
                            .font(semibold_font())
                            .color(p.brand),
                        text(item)
                            .size(13.5)
                            .line_height(1.5)
                            .shaping(text::Shaping::Advanced)
                            .color(p.ink_1),
                    ]
                    .spacing(8)
                    .align_y(Alignment::Start),
                );
            }
            MdBlock::Table { headers, rows } => {
                let mut tcol = column![].spacing(0);
                let mut hrow = row![].spacing(0).width(Length::Fill);
                for h in headers {
                    hrow = hrow.push(
                        container(
                            text(h)
                                .size(12.0)
                                .font(semibold_font())
                                .shaping(text::Shaping::Advanced)
                                .color(p.ink_1),
                        )
                        .width(Length::Fill)
                        .padding(Padding::from([6, 10]))
                        .style(move |_| flat_surface(p.bg_subtle, 0.0)),
                    );
                }
                tcol = tcol.push(hrow).push(divider_h(p));
                for (ridx, r) in rows.into_iter().enumerate() {
                    let row_bg = if ridx % 2 == 1 { p.bg_panel } else { p.bg_card };
                    let mut drow = row![].spacing(0).width(Length::Fill);
                    for cell in r {
                        drow = drow.push(
                            container(
                                text(cell)
                                    .size(12.0)
                                    .shaping(text::Shaping::Advanced)
                                    .color(p.ink_2),
                            )
                            .width(Length::Fill)
                            .padding(Padding::from([6, 10]))
                            .style(move |_| flat_surface(row_bg, 0.0)),
                        );
                    }
                    tcol = tcol.push(drow);
                }
                col = col.push(
                    container(tcol)
                        .width(Length::Fill)
                        .style(move |_| bordered_card(p.bg_card, p.border, 8.0)),
                );
            }
            MdBlock::Rule => {
                col = col.push(container(divider_h(p)).padding(Padding::from([6, 0])));
            }
        }
    }

    col.into()
}
