//! Shared SDK for QuickAgent external native Iced studio binaries.

pub mod cli;
pub mod client;
pub mod headless;
pub mod markdown_view;
pub mod numbered_editor;
pub mod theme;

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::Path;

    #[test]
    fn cross_platform_path_helpers_handle_windows_verbatim_and_backslashes() {
        let stripped = client::strip_verbatim_prefix(Path::new(r"\\?\C:\Users\dev\notes.md"));
        assert_eq!(stripped.to_string_lossy(), r"C:\Users\dev\notes.md");
        assert_eq!(
            client::normalize_posix_path(r"\\?\D:\repo\docs\README.md"),
            "D:/repo/docs/README.md"
        );
        assert_eq!(client::file_basename(r"C:\work\demo\spec.pdf"), "spec.pdf");
        assert_eq!(client::file_basename("/home/u/data/app.sqlite"), "app.sqlite");
    }

    #[test]
    fn cli_parser_supports_studio_and_headless_flags() {
        let argv: Vec<String> = [
            "db-iced",
            "--kernel-url",
            "http://127.0.0.1:41200",
            "--workspace",
            "/tmp/ws",
            "--theme",
            "dark",
            "--headless",
            "--scale",
            "1.5",
            "--size",
            "1280x800",
            "--crop",
            "10,20,300,200",
            "--zoom",
            "2",
        ]
        .into_iter()
        .map(str::to_owned)
        .collect();
        let parsed = cli::parse_launch_args("db", &argv).unwrap();
        assert_eq!(parsed.kernel_url.as_deref(), Some("http://127.0.0.1:41200"));
        assert_eq!(parsed.theme, theme::StudioTone::Dark);
        assert!(parsed.headless);
        assert_eq!(parsed.scale, 1.5);
        assert_eq!(parsed.size.width, 1280.0);
        assert_eq!(parsed.crop, Some([10.0, 20.0, 300.0, 200.0]));
        assert_eq!(parsed.zoom, 2);
    }

    #[test]
    fn markdown_outline_skips_fenced_code_headings() {
        let md = "# Title\n\n```bash\n# not a heading\n```\n\n## Section A\n### Sub 1\n";
        let headings = markdown_view::extract_outline(md);
        assert_eq!(headings.len(), 3);
        assert_eq!(headings[0].title, "Title");
        assert_eq!(headings[0].line, 1);
        assert_eq!(headings[1].level, 2);
        assert_eq!(headings[1].line, 7);
        assert_eq!(headings[2].level, 3);
        assert_eq!(headings[2].title, "Sub 1");
    }

    #[test]
    fn crop_and_zoom_preserves_exact_pixels() {
        let rgba = vec![
            10, 20, 30, 255, 40, 50, 60, 255,
            70, 80, 90, 255, 100, 110, 120, 255,
        ];
        let (out, w, h) =
            headless::apply_crop_and_zoom(&rgba, 2, 2, 1.0, Some([1.0, 1.0, 1.0, 1.0]), 2).unwrap();
        assert_eq!((w, h), (2, 2));
        assert_eq!(&out[0..4], &[100, 110, 120, 255]);
        assert_eq!(&out[12..16], &[100, 110, 120, 255]);
    }
}
