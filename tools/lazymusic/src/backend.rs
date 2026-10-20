//! 与本地 Python 后端（backend/server.py）通信。
//! 极简 HTTP/1.1 GET，只连 127.0.0.1 —— 不引第三方 HTTP 库（本地无 TLS 需求）。

use serde::Deserialize;
use std::io::{BufRead, BufReader, Read, Write};
use std::net::TcpStream;
use std::path::PathBuf;
use std::process::{Child, Command, Stdio};
use std::time::{Duration, Instant};

#[derive(Debug, Clone, Deserialize, Default, PartialEq)]
pub struct Song {
    #[serde(default)]
    pub mid: String,
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub singer: String,
    #[serde(default)]
    pub album: String,
    #[serde(default)]
    pub duration: u32,
}

/// 项目根（编译期确定）：tools/lazymusic
pub fn project_dir() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

pub struct Backend {
    port: u16,
    child: Option<Child>,
}

impl Backend {
    /// 启动后端；若设了 LAZYMUSIC_PORT 则直接复用已有实例（调试用）
    pub fn start() -> Result<Backend, String> {
        if let Ok(p) = std::env::var("LAZYMUSIC_PORT") {
            if let Ok(port) = p.parse::<u16>() {
                return Ok(Backend { port, child: None });
            }
        }
        let dir = project_dir();
        let python = dir.join(".venv/Scripts/python.exe");
        if !python.exists() {
            return Err(format!(
                "缺少后端 venv：{}\n请先：uv venv .venv && uv pip install -r backend/requirements.txt",
                python.display()
            ));
        }
        let mut child = Command::new(&python)
            .arg(dir.join("backend/server.py"))
            .args(["--port", "0"])
            .current_dir(&dir)
            .stdout(Stdio::piped())
            .stderr(Stdio::piped())
            .spawn()
            .map_err(|e| format!("启动后端失败: {e}"))?;

        let stdout = child.stdout.take().ok_or("拿不到后端 stdout")?;
        let mut reader = BufReader::new(stdout);
        let deadline = Instant::now() + Duration::from_secs(30);
        let mut port: Option<u16> = None;
        let mut line = String::new();
        while Instant::now() < deadline {
            line.clear();
            if reader.read_line(&mut line).unwrap_or(0) == 0 {
                break;
            }
            if let Some(rest) = line.trim().strip_prefix("LAZYMUSIC_BACKEND_READY port=") {
                port = rest.trim().parse::<u16>().ok();
                break;
            }
        }
        let port = port.ok_or_else(|| "后端未在 30 秒内就绪".to_string())?;
        // 继续读走剩余输出，避免管道写满把后端卡死
        std::thread::spawn(move || {
            let mut sink = Vec::new();
            let _ = reader.read_to_end(&mut sink);
        });
        Ok(Backend {
            port,
            child: Some(child),
        })
    }

    pub fn port(&self) -> u16 {
        self.port
    }

    pub fn get_json(&self, path: &str) -> Result<serde_json::Value, String> {
        let body = self.get_raw(path)?;
        serde_json::from_str(&body).map_err(|e| {
            format!(
                "JSON 解析失败: {e} :: {}",
                body.chars().take(160).collect::<String>()
            )
        })
    }

    fn get_raw(&self, path: &str) -> Result<String, String> {
        let mut s =
            TcpStream::connect(("127.0.0.1", self.port)).map_err(|e| format!("连后端失败: {e}"))?;
        let _ = s.set_read_timeout(Some(Duration::from_secs(90)));
        let req = format!("GET {path} HTTP/1.1\r\nHost: 127.0.0.1\r\nConnection: close\r\n\r\n");
        s.write_all(req.as_bytes())
            .map_err(|e| format!("请求失败: {e}"))?;
        let mut buf = Vec::new();
        s.read_to_end(&mut buf)
            .map_err(|e| format!("读响应失败: {e}"))?;
        let text = String::from_utf8_lossy(&buf);
        match text.split_once("\r\n\r\n") {
            Some((_, body)) => Ok(body.to_string()),
            None => Err(format!(
                "响应异常: {}",
                text.chars().take(160).collect::<String>()
            )),
        }
    }

    /// 拉歌曲列表（/list/<id> 或 /search）
    pub fn songs(&self, path: &str) -> Result<Vec<Song>, String> {
        let v = self.get_json(path)?;
        if let Some(err) = v.get("error").and_then(|e| e.as_str()) {
            return Err(err.to_string());
        }
        let arr = v
            .get("songs")
            .cloned()
            .unwrap_or_else(|| serde_json::Value::Array(vec![]));
        serde_json::from_value(arr).map_err(|e| format!("歌曲解析失败: {e}"))
    }

    /// 取播放地址（每次实时请求，后端不缓存）
    pub fn play_url(&self, mid: &str, quality: &str) -> Result<(String, String), String> {
        let v = self.get_json(&format!("/play?mid={mid}&quality={quality}"))?;
        if let Some(err) = v.get("error").and_then(|e| e.as_str()) {
            return Err(err.to_string());
        }
        let q = v
            .get("quality")
            .and_then(|x| x.as_str())
            .unwrap_or("?")
            .to_string();
        let u = v
            .get("url")
            .and_then(|x| x.as_str())
            .unwrap_or("")
            .to_string();
        if u.is_empty() {
            return Err("没有播放地址".into());
        }
        Ok((q, u))
    }

    pub fn lyric(&self, mid: &str) -> Result<String, String> {
        let v = self.get_json(&format!("/lyric?mid={mid}"))?;
        Ok(v.get("text")
            .and_then(|x| x.as_str())
            .unwrap_or("")
            .to_string())
    }

    pub fn login_qr(&self) -> Result<serde_json::Value, String> {
        self.get_json("/login/qr?type=mobile")
    }

    pub fn login_status(&self) -> Result<serde_json::Value, String> {
        self.get_json("/login/status")
    }
}

impl Drop for Backend {
    fn drop(&mut self) {
        if let Some(c) = self.child.as_mut() {
            let _ = c.kill();
        }
    }
}

pub fn fmt_time(secs: f64) -> String {
    if !secs.is_finite() || secs < 0.0 {
        return "--:--".into();
    }
    let t = secs as u64;
    format!("{:02}:{:02}", t / 60, t % 60)
}

/// 最小 URL 编码：非 unreserved 字节一律 %XX（搜索词含中文时必须）
pub fn pct(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for b in s.as_bytes() {
        match *b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'_' | b'.' | b'~' => {
                out.push(*b as char)
            }
            _ => out.push_str(&format!("%{b:02X}")),
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pct_encodes_chinese_and_spaces() {
        assert_eq!(pct("稻香"), "%E7%A8%BB%E9%A6%99");
        assert_eq!(pct("a b"), "a%20b");
        assert_eq!(pct("A-Z_0.9~"), "A-Z_0.9~");
    }

    #[test]
    fn time_formatting() {
        assert_eq!(fmt_time(0.0), "00:00");
        assert_eq!(fmt_time(65.4), "01:05");
        assert_eq!(fmt_time(f64::NAN), "--:--");
    }
}
