//! 与本地 Python 后端（backend/server.py）通信。
//! 极简 HTTP/1.1 GET，只连 127.0.0.1 —— 不引第三方 HTTP 库（本地无 TLS 需求）。

use serde::{Deserialize, Serialize};
use std::fs::File;
use std::io::{BufRead, BufReader, Read, Write};
use std::net::TcpStream;
use std::path::PathBuf;
use std::process::{Child, Command, Stdio};
use std::time::{Duration, Instant};

#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct Song {
    #[serde(default)]
    pub id: u64,
    #[serde(default, rename = "type")]
    pub song_type: u32,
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
    /// 封面地址（QQ 免登录 CDN，300x300 jpg）
    #[serde(default)]
    pub cover: String,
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
        // 后端 stderr 落日志：起不来时这是唯一线索（以前丢掉了，吃了大亏）
        let log_path = std::env::var("LOCALAPPDATA")
            .map(|p| PathBuf::from(p).join("lazymusic").join("backend.log"))
            .unwrap_or_else(|_| std::env::temp_dir().join("lazymusic-backend.log"));
        if let Some(parent) = log_path.parent() {
            let _ = std::fs::create_dir_all(parent);
        }
        let log = File::create(&log_path).map_err(|e| format!("建后端日志失败: {e}"))?;

        let mut child = Command::new(&python)
            .arg(dir.join("backend/server.py"))
            .args(["--port", "0", "--parent-pid", &std::process::id().to_string()])
            .current_dir(&dir)
            .stdout(Stdio::piped())
            .stderr(Stdio::from(log))
            .spawn()
            .map_err(|e| format!("启动后端失败({}): {e}", python.display()))?;

        let stdout = child.stdout.take().ok_or("拿不到后端 stdout")?;
        let port_file = log_path.with_file_name("backend.port");
        let _ = std::fs::remove_file(&port_file);

        // 通道 1：后台线程逐行读 stdout（顺带把管道读走，避免写满阻塞后端），就绪行经 channel 送回
        let (tx, rx) = std::sync::mpsc::channel::<u16>();
        std::thread::spawn(move || {
            drain_lines(BufReader::new(stdout), |line| {
                if let Some(p) = parse_ready_port(line) {
                    let _ = tx.send(p);
                }
            });
        });

        // 通道 2：轮询端口文件。两个通道都不阻塞主线程。
        let deadline = Instant::now() + Duration::from_secs(30);
        let mut port: Option<u16> = None;
        while Instant::now() < deadline {
            if let Ok(p) = rx.try_recv() {
                port = Some(p);
                break;
            }
            if let Ok(txt) = std::fs::read_to_string(&port_file) {
                if let Ok(p) = txt.trim().parse::<u16>() {
                    port = Some(p);
                    break;
                }
            }
            if let Ok(Some(st)) = child.try_wait() {
                let tail = std::fs::read_to_string(&log_path)
                    .map(|t| t.lines().rev().take(6).collect::<Vec<_>>().join(" | "))
                    .unwrap_or_default();
                return Err(format!(
                    "后端启动即退出（{st}）。\n  日志: {}\n  尾部: {}\n  常见原因: venv 缺依赖 → cd {} && uv pip install -r backend/requirements.txt",
                    log_path.display(),
                    if tail.trim().is_empty() { "(空)".to_string() } else { tail },
                    dir.display()
                ));
            }
            std::thread::sleep(Duration::from_millis(150));
        }
        let port = match port {
            Some(p) => p,
            None => {
                let tail = std::fs::read_to_string(&log_path)
                    .map(|t| t.lines().rev().take(6).collect::<Vec<_>>().join(" | "))
                    .unwrap_or_default();
                let _ = child.kill();
                return Err(format!(
                    "后端未在 30 秒内就绪。\n  日志: {}\n  尾部: {}\n  自查: {}\n  （常见原因：venv 缺依赖 → cd {} && uv pip install -r backend/requirements.txt）",
                    log_path.display(),
                    if tail.trim().is_empty() { "(空)".to_string() } else { tail },
                    python.display(),
                    dir.display()
                ));
            }
        };
        Ok(Backend {
            port,
            child: Some(child),
        })
    }

    pub fn port(&self) -> u16 {
        self.port
    }

    pub fn get_json(&self, path: &str) -> Result<serde_json::Value, String> {
        fetch_json(self.port, path)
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
    pub fn play_url(
        &self,
        mid: &str,
        quality: &str,
    ) -> Result<(String, String, Option<String>), String> {
        play_url_on(self.port, mid, quality)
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

/// 解析后端就绪行里的端口
fn parse_ready_port(line: &str) -> Option<u16> {
    line.trim()
        .strip_prefix("LAZYMUSIC_BACKEND_READY port=")?
        .trim()
        .parse()
        .ok()
}

/// 逐行读完整个管道。后端在 Windows 上可能吐 GBK 字节，按 UTF-8 严格读会返回 Err，
/// 读线程一退出管道就没人读了，后端下一次 print 会 OSError——所以坏字节只做有损转换，不停读。
fn drain_lines<R: BufRead>(mut reader: R, mut on_line: impl FnMut(&str)) {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_until(b'\n', &mut buf) {
            Ok(0) => break,
            Ok(_) => on_line(&String::from_utf8_lossy(&buf)),
            Err(e) if e.kind() == std::io::ErrorKind::Interrupted => {}
            Err(_) => break,
        }
    }
}

/// 只依赖端口号的请求实现——后台线程可以自己造一个，不必共享 &Backend
pub fn get_raw_on(port: u16, path: &str) -> Result<String, String> {
    let mut s = TcpStream::connect(("127.0.0.1", port)).map_err(|e| format!("连后端失败: {e}"))?;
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

/// 后台线程可用的 JSON 请求
pub fn fetch_json(port: u16, path: &str) -> Result<serde_json::Value, String> {
    let body = get_raw_on(port, path)?;
    serde_json::from_str(&body).map_err(|e| {
        format!(
            "JSON 解析失败: {e} :: {}",
            body.chars().take(160).collect::<String>()
        )
    })
}

/// 后台线程可用的歌曲列表请求
pub fn fetch_songs(port: u16, path: &str) -> Result<Vec<Song>, String> {
    let v = fetch_json(port, path)?;
    if let Some(err) = v.get("error").and_then(|e| e.as_str()) {
        return Err(err.to_string());
    }
    let arr = v
        .get("songs")
        .cloned()
        .unwrap_or_else(|| serde_json::Value::Array(vec![]));
    serde_json::from_value(arr).map_err(|e| format!("歌曲解析失败: {e}"))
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

/// 只依赖端口的取地址实现（后台线程用）
pub fn play_url_on(
    port: u16,
    mid: &str,
    quality: &str,
) -> Result<(String, String, Option<String>), String> {
    let v = fetch_json(port, &format!("/play?mid={mid}&quality={quality}"))?;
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
    let note = v
        .get("note")
        .and_then(|x| x.as_str())
        .filter(|s| !s.is_empty())
        .map(|s| s.to_string());
    Ok((q, u, note))
}

/// 猜你喜欢：取下一批（后端保证会话内不重复）。seen = 客户端已持有的 mid 列表
pub fn fetch_next_guess(port: u16, seen: &str, n: usize) -> Result<Vec<Song>, String> {
    let v = fetch_json(port, &format!("/next/guess?seen={seen}&n={n}"))?;
    if let Some(err) = v.get("error").and_then(|e| e.as_str()) {
        return Err(err.to_string());
    }
    let arr = v.get("songs").cloned().ok_or("后端没返回歌曲列表")?;
    serde_json::from_value(arr).map_err(|e| format!("歌曲解析失败: {e}"))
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
    fn drain_lines_survives_non_utf8_and_still_finds_ready_line() {
        // GBK 编码的「等待扫码」：严格 UTF-8 读会 Err，读线程退出后管道就没人读了
        let mut data: Vec<u8> = vec![0xB5, 0xC8, 0xB4, 0xFD, 0xC9, 0xA8, 0xC2, 0xEB, b'\n'];
        data.extend_from_slice(b"LAZYMUSIC_BACKEND_READY port=4321\n");
        data.extend_from_slice(b"after\n");
        let mut seen = Vec::new();
        drain_lines(std::io::Cursor::new(data), |l| seen.push(l.to_string()));
        assert_eq!(seen.len(), 3, "坏字节那一行之后还要继续读: {seen:?}");
        assert_eq!(parse_ready_port(&seen[1]), Some(4321));
        assert_eq!(seen[2], "after\n");
    }

    #[test]
    fn ready_line_parsing() {
        assert_eq!(
            parse_ready_port("LAZYMUSIC_BACKEND_READY port=80\r\n"),
            Some(80)
        );
        assert_eq!(parse_ready_port("[12:00:00] hello"), None);
    }

    #[test]
    fn time_formatting() {
        assert_eq!(fmt_time(0.0), "00:00");
        assert_eq!(fmt_time(65.4), "01:05");
        assert_eq!(fmt_time(f64::NAN), "--:--");
    }
}
