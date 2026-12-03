#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]
mod package;
mod ui;

use quickagent_iced_sdk::{cli::parse_launch_args, headless::run_headless_cli, theme};

fn main() -> iced::Result {
    let args =
        parse_launch_args("ppt", &std::env::args().collect::<Vec<_>>()).unwrap_or_else(|e| {
            eprintln!("{e:#}");
            std::process::exit(2)
        });
    if args.is_headless_mode() {
        if let Err(e) = run_headless_cli::<ui::Ppt>(&args) {
            eprintln!("{e:#}");
            std::process::exit(1);
        }
        return Ok(());
    }
    let size = args.size;
    iced::application(
        move || ui::Ppt::start(&args),
        ui::Ppt::update_ui,
        ui::Ppt::view_ui,
    )
    .title("PowerPoint Studio · QuickAgent")
    .theme(|s: &ui::Ppt| s.tone.iced_theme())
    .default_font(theme::ui_font())
    .window(iced::window::Settings {
        size,
        min_size: Some(iced::Size::new(960., 620.)),
        ..Default::default()
    })
    .subscription(ui::subscription)
    .run()
}
