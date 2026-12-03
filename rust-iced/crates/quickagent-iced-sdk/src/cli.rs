//! Standard CLI parser shared by all external QuickAgent Iced studios.
//!
//! Supports both normal GUI launch flags (`--kernel-url`, `--plugin-id`,
//! `--workspace`, `--file`, `--theme`) and the universal QuickAgent
//! `--headless` / `--headless-repl` / `--list-presets` verification flags.

use crate::theme::StudioTone;
use anyhow::{Result, bail};
use iced::Size;

#[derive(Debug, Clone)]
pub struct StudioLaunchArgs {
    pub kernel_url: Option<String>,
    pub auth_token: Option<String>,
    pub plugin_id: String,
    pub workspace: Option<String>,
    pub file: Option<String>,
    pub theme: StudioTone,

    // Headless protocol flags
    pub headless: bool,
    pub repl: bool,
    pub list_presets: bool,
    pub help: bool,
    pub size: Size,
    pub scale: f32,
    pub backend: Option<String>,
    pub state: Option<String>,
    pub out: Option<String>,
    pub crop: Option<[f32; 4]>,
    pub zoom: u32,
    pub dump_tree: bool,
    pub tree_filter: Option<String>,
    pub script_path: Option<String>,
    pub settle_ms: u64,
}

impl StudioLaunchArgs {
    pub fn default_for(plugin_id: &str) -> Self {
        Self {
            kernel_url: std::env::var("QUICKAGENT_KERNEL_URL")
                .ok()
                .filter(|s| !s.trim().is_empty()),
            auth_token: std::env::var("QUICKAGENT_TOKEN")
                .ok()
                .filter(|s| !s.trim().is_empty()),
            plugin_id: plugin_id.to_owned(),
            workspace: std::env::var("QUICKAGENT_WORKSPACE")
                .ok()
                .filter(|s| !s.trim().is_empty()),
            file: None,
            theme: StudioTone::PureWhite,
            headless: false,
            repl: false,
            list_presets: false,
            help: false,
            size: Size::new(1360.0, 860.0),
            scale: 1.0,
            backend: None,
            state: None,
            out: None,
            crop: None,
            zoom: 1,
            dump_tree: false,
            tree_filter: None,
            script_path: None,
            settle_ms: 25,
        }
    }

    pub fn is_headless_mode(&self) -> bool {
        self.headless || self.repl || self.list_presets || self.help
    }
}

pub fn parse_launch_args(plugin_id: &str, args: &[String]) -> Result<StudioLaunchArgs> {
    let mut cfg = StudioLaunchArgs::default_for(plugin_id);
    let mut i = 1;
    while i < args.len() {
        let arg = args[i].as_str();
        let next = |i: &mut usize, flag: &str| -> Result<String> {
            *i += 1;
            args.get(*i)
                .cloned()
                .ok_or_else(|| anyhow::anyhow!("missing value for {flag}"))
        };
        match arg {
            "--headless" => cfg.headless = true,
            "--headless-repl" => {
                cfg.headless = true;
                cfg.repl = true;
            }
            "--list-presets" => cfg.list_presets = true,
            "--headless-help" | "-h" | "--help" => cfg.help = true,
            "--kernel-url" => cfg.kernel_url = Some(next(&mut i, "--kernel-url")?),
            "--plugin-id" => cfg.plugin_id = next(&mut i, "--plugin-id")?,
            "--workspace" => cfg.workspace = Some(next(&mut i, "--workspace")?),
            "--file" => cfg.file = Some(next(&mut i, "--file")?),
            "--theme" => cfg.theme = StudioTone::parse(&next(&mut i, "--theme")?),
            "--size" => cfg.size = parse_size(&next(&mut i, "--size")?)?,
            "--scale" => {
                let raw = next(&mut i, "--scale")?;
                cfg.scale = raw
                    .parse::<f32>()
                    .map_err(|_| anyhow::anyhow!("invalid --scale `{raw}`"))?
                    .clamp(0.5, 4.0);
            }
            "--backend" => cfg.backend = Some(next(&mut i, "--backend")?),
            "--state" => cfg.state = Some(next(&mut i, "--state")?),
            "--out" => cfg.out = Some(next(&mut i, "--out")?),
            "--crop" => cfg.crop = Some(parse_crop(&next(&mut i, "--crop")?)?),
            "--zoom" => {
                let raw = next(&mut i, "--zoom")?;
                cfg.zoom = raw
                    .parse::<u32>()
                    .map_err(|_| anyhow::anyhow!("invalid --zoom `{raw}`"))?
                    .clamp(1, 8);
            }
            "--dump-tree" => cfg.dump_tree = true,
            "--tree-filter" => cfg.tree_filter = Some(next(&mut i, "--tree-filter")?),
            "--script" => cfg.script_path = Some(next(&mut i, "--script")?),
            "--settle-ms" => {
                let raw = next(&mut i, "--settle-ms")?;
                cfg.settle_ms = raw
                    .parse::<u64>()
                    .map_err(|_| anyhow::anyhow!("invalid --settle-ms `{raw}`"))?
                    .min(30_000);
            }
            other if !other.starts_with('-') && cfg.file.is_none() => {
                cfg.file = Some(other.to_owned());
            }
            other => {
                bail!("unknown argument `{other}` (use --headless-help for usage)");
            }
        }
        i += 1;
    }
    Ok(cfg)
}

fn parse_size(raw: &str) -> Result<Size> {
    let parts: Vec<&str> = raw.split(['x', 'X', ',']).collect();
    if parts.len() != 2 {
        bail!("invalid --size `{raw}`, expected WxH (e.g. 1360x860)");
    }
    let w = parts[0].trim().parse::<f32>()?;
    let h = parts[1].trim().parse::<f32>()?;
    Ok(Size::new(w.clamp(320.0, 4096.0), h.clamp(240.0, 4096.0)))
}

fn parse_crop(raw: &str) -> Result<[f32; 4]> {
    let nums: Result<Vec<f32>, _> = raw.split(',').map(|s| s.trim().parse::<f32>()).collect();
    let nums = nums.map_err(|_| anyhow::anyhow!("invalid --crop `{raw}`, expected x,y,w,h"))?;
    if nums.len() != 4 {
        bail!("invalid --crop `{raw}`, expected 4 numbers x,y,w,h");
    }
    Ok([nums[0], nums[1], nums[2], nums[3]])
}
