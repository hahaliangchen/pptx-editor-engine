//! Cross-platform workspace path helpers and QuickAgent kernel HTTP bridge.

use anyhow::{Context, Result, anyhow, bail, ensure};
use reqwest::blocking::Client;
use serde_json::{Value, json};
use std::path::{Component, Path, PathBuf};
use std::time::Duration;

/// Strip Windows verbatim `\\?\` or `//?/` prefix before display, comparison,
/// or passing paths to child tools.
pub fn strip_verbatim_prefix(path: &Path) -> PathBuf {
    let raw = path.to_string_lossy();
    if let Some(rest) = raw.strip_prefix(r"\\?\UNC\") {
        return PathBuf::from(format!(r"\\{rest}"));
    }
    if let Some(rest) = raw.strip_prefix(r"\\?\") {
        return PathBuf::from(rest);
    }
    if let Some(rest) = raw.strip_prefix("//?/") {
        return PathBuf::from(rest);
    }
    path.to_path_buf()
}

/// Normalize path separators to POSIX `/` for protocol JSON and UI display.
pub fn normalize_posix_path(raw: &str) -> String {
    let cleaned = raw
        .strip_prefix(r"\\?\")
        .or_else(|| raw.strip_prefix("//?/"))
        .unwrap_or(raw);
    cleaned.replace('\\', "/")
}

/// Cross-platform basename extraction handling both `/` and `\`.
pub fn file_basename(raw: &str) -> String {
    let norm = normalize_posix_path(raw);
    let trimmed = norm.trim_end_matches('/');
    trimmed
        .rsplit('/')
        .next()
        .filter(|s| !s.is_empty())
        .unwrap_or(trimmed)
        .to_owned()
}

/// Resolve a relative or absolute path strictly within `workspace_root`.
pub fn resolve_within_workspace(workspace_root: &Path, raw: &str) -> Result<PathBuf> {
    let root = strip_verbatim_prefix(
        &workspace_root
            .canonicalize()
            .with_context(|| format!("canonicalize workspace {}", workspace_root.display()))?,
    );
    let trimmed = raw
        .trim()
        .strip_prefix(r"\\?\")
        .or_else(|| raw.trim().strip_prefix("//?/"))
        .unwrap_or(raw.trim());
    #[cfg(windows)]
    let normalized = trimmed.replace('/', "\\");
    #[cfg(not(windows))]
    let normalized = trimmed.replace('\\', "/");

    let input = Path::new(&normalized);
    let candidate = if input.is_absolute() {
        input.to_path_buf()
    } else {
        let mut joined = root.clone();
        for comp in input.components() {
            match comp {
                Component::CurDir => {}
                Component::ParentDir => bail!("path `{raw}` attempts parent traversal"),
                other => joined.push(other.as_os_str()),
            }
        }
        joined
    };
    let clean = strip_verbatim_prefix(
        &candidate
            .canonicalize()
            .unwrap_or_else(|_| candidate.clone()),
    );
    ensure!(
        clean.starts_with(&root),
        "path `{raw}` escapes workspace root `{}`",
        root.display()
    );
    Ok(clean)
}

#[derive(Clone)]
pub struct KernelStudioClient {
    pub base_url: String,
    pub plugin_id: String,
    pub workspace_root: Option<String>,
    pub auth_token: Option<String>,
    http: Client,
}

impl KernelStudioClient {
    pub fn new(
        base_url: String,
        plugin_id: String,
        workspace_root: Option<String>,
        auth_token: Option<String>,
    ) -> Result<Self> {
        let http = Client::builder()
            .no_proxy()
            .timeout(Duration::from_secs(60))
            .build()
            .context("create HTTP client for QuickAgent studio")?;
        Ok(Self {
            base_url: base_url.trim_end_matches('/').to_owned(),
            plugin_id,
            workspace_root,
            auth_token,
            http,
        })
    }

    fn apply_auth(&self, req: reqwest::blocking::RequestBuilder) -> reqwest::blocking::RequestBuilder {
        if let Some(ref tok) = self.auth_token {
            req.header("x-quickagent-token", tok)
        } else {
            req
        }
    }

    /// Build `/agent/skill-packages/{plugin_id}/local-api/{endpoint}` URL.
    pub fn local_api_url(&self, endpoint: &str) -> String {
        let clean = endpoint.trim_start_matches('/');
        format!(
            "{}/agent/skill-packages/{}/local-api/{clean}",
            self.base_url,
            urlencoding::encode(&self.plugin_id)
        )
    }

    /// Send GET JSON request to this plugin's `local_service` through the kernel proxy.
    pub fn local_get_json(&self, endpoint: &str, query: &[(&str, String)]) -> Result<Value> {
        let mut url = reqwest::Url::parse(&self.local_api_url(endpoint))?;
        {
            let mut pairs = url.query_pairs_mut();
            if let Some(ref ws) = self.workspace_root {
                pairs.append_pair("workspace_root", ws);
            }
            for (k, v) in query {
                pairs.append_pair(k, v);
            }
        }
        let resp = self.apply_auth(self.http.get(url)).send()?;
        parse_json_response(resp)
    }

    /// Send POST JSON request to this plugin's `local_service` through the kernel proxy.
    pub fn local_post_json(&self, endpoint: &str, mut body: Value) -> Result<Value> {
        if let Some(ref ws) = self.workspace_root
            && let Some(obj) = body.as_object_mut()
        {
            obj.entry("workspace_root".to_owned())
                .or_insert_with(|| Value::String(ws.clone()));
        }
        let resp = self
            .apply_auth(self.http.post(self.local_api_url(endpoint)).json(&body))
            .send()?;
        parse_json_response(resp)
    }

    /// Send DELETE JSON request to this plugin's `local_service` through the kernel proxy.
    pub fn local_delete_json(&self, endpoint: &str) -> Result<Value> {
        let mut url = reqwest::Url::parse(&self.local_api_url(endpoint))?;
        if let Some(ref ws) = self.workspace_root {
            url.query_pairs_mut().append_pair("workspace_root", ws);
        }
        let resp = self.apply_auth(self.http.delete(url)).send()?;
        parse_json_response(resp)
    }

    /// Report active view selection/context back to QuickAgent's companion AI chat.
    pub fn report_studio_context(&self, badge: &str, detail: &str, prompt_text: &str) -> Result<()> {
        let url = format!(
            "{}/agent/skill-packages/{}/studio-context",
            self.base_url,
            urlencoding::encode(&self.plugin_id)
        );
        let body = json!({
            "plugin_id": self.plugin_id,
            "workspace_root": self.workspace_root,
            "badge": badge,
            "detail": detail,
            "prompt_text": prompt_text,
        });
        let _ = self.apply_auth(self.http.post(url).json(&body)).send();
        Ok(())
    }
}

fn parse_json_response(resp: reqwest::blocking::Response) -> Result<Value> {
    let status = resp.status();
    let text = resp.text().unwrap_or_default();
    if !status.is_success() {
        if let Ok(v) = serde_json::from_str::<Value>(&text)
            && let Some(err) = v.get("error").and_then(Value::as_str)
        {
            return Err(anyhow!("{err} (HTTP {status})"));
        }
        bail!("HTTP {status}: {}", text.chars().take(240).collect::<String>());
    }
    serde_json::from_str(&text)
        .with_context(|| format!("decode JSON response: {}", text.chars().take(160).collect::<String>()))
}
