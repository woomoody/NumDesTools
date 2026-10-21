//! mpv 播放器控制：进程管理 + JSON IPC（Windows 命名管道）。

use serde_json::{json, Value};
use std::fs::{File, OpenOptions};
use std::io::{BufRead, BufReader, Write};
use std::path::PathBuf;
use std::process::{Child, Command, Stdio};
use std::time::{Duration, Instant};

pub const PIPE: &str = r"\\.\pipe\lazymusic-mpv";

/// 找 mpv：环境变量 > scoop 安装 > PATH
pub fn find_mpv() -> Result<PathBuf, String> {
    if let Ok(p) = std::env::var("LAZYMUSIC_MPV") {
        let pb = PathBuf::from(p);
        if pb.exists() {
            return Ok(pb);
        }
    }
    if let Ok(home) = std::env::var("USERPROFILE") {
        let p = PathBuf::from(home).join("scoop/apps/mpv/current/mpv.exe");
        if p.exists() {
            return Ok(p);
        }
    }
    Ok(PathBuf::from("mpv"))
}

pub struct Mpv {
    child: Option<Child>,
    pipe: Option<File>,
    reader: Option<BufReader<File>>,
    next_id: i64,
}

/// 打开 IPC 管道（把真实 OS 错误带出来，便于诊断）
fn open_pipe() -> Result<File, String> {
    OpenOptions::new()
        .read(true)
        .write(true)
        .open(PIPE)
        .map_err(|e| format!("{e} (os error {:?})", e.raw_os_error()))
}

impl Mpv {
    /// 起一个常驻 mpv（--idle=yes，靠 IPC 命令换歌）。
    /// 若已有别的 mpv 占着同名管道，则复用它而不是再起一个。
    pub fn spawn() -> Result<Mpv, String> {
        // 先试着连现成的管道（上次没退干净的 mpv）
        if let Ok(f) = open_pipe() {
            let reader = BufReader::new(f.try_clone().map_err(|e| e.to_string())?);
            let mut re = Mpv {
                child: None,
                pipe: Some(f),
                reader: Some(reader),
                next_id: 1,
            };
            // 复用的进程可能是旧参数起的，运行时也把 keep-open 设上（保证播完能被看到）
            let _ = re.set_keep_open();
            return Ok(re);
        }

        let exe = find_mpv()?;
        // 注意：mpv 只接受 --opt=value 单段写法，'-opt value' 会直接 Fatal（别踩）
        let ipc_arg = format!("--input-ipc-server={PIPE}");
        let child = Command::new(&exe)
            .args([
                "--no-video",
                "--idle=yes",
                // 关键：没有 keep-open 时，mpv 播完就卸载文件，eof-reached 立刻变回 false，
                // 每秒轮询必漏 —— 连播会一直不触发。
                "--keep-open=yes",
                "--no-terminal",
                "--msg-level=all=warn",
            ])
            .arg(&ipc_arg)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("启动 mpv 失败({}): {e}", exe.display()))?;
        let mut child = Some(child);

        let deadline = Instant::now() + Duration::from_secs(10);
        let mut last_err = String::from("(还没试)");
        let mut exited: Option<String> = None;
        while Instant::now() < deadline {
            match open_pipe() {
                Ok(f) => {
                    let reader = BufReader::new(f.try_clone().map_err(|e| e.to_string())?);
                    return Ok(Mpv {
                        child,
                        pipe: Some(f),
                        reader: Some(reader),
                        next_id: 1,
                    });
                }
                Err(e) => last_err = e,
            }
            if exited.is_none() {
                if let Some(c) = child.as_mut() {
                    if let Ok(Some(st)) = c.try_wait() {
                        exited = Some(format!("{st}"));
                    }
                }
            }
            std::thread::sleep(Duration::from_millis(150));
        }
        let why = match exited {
            Some(st) => format!("mpv 进程已退出（{st}）"),
            None => format!("mpv 仍在运行但未建出管道：{last_err}"),
        };
        Err(format!("连不上 mpv IPC 管道：{why}"))
    }

    /// 发一条命令并等它的回包（忽略中间的事件通知）
    fn send(&mut self, mut cmd: Value) -> Result<Value, String> {
        let id = self.next_id;
        self.next_id += 1;
        cmd["request_id"] = json!(id);
        let line = format!("{cmd}\n");
        {
            let f = self.pipe.as_mut().ok_or("mpv 未连接")?;
            f.write_all(line.as_bytes())
                .map_err(|e| format!("写 IPC 失败: {e}"))?;
            f.flush().ok();
        }
        let deadline = Instant::now() + Duration::from_secs(10);
        let mut buf = String::new();
        while Instant::now() < deadline {
            buf.clear();
            let n = {
                let r = self.reader.as_mut().ok_or("mpv 未连接")?;
                r.read_line(&mut buf)
                    .map_err(|e| format!("读 IPC 失败: {e}"))?
            };
            if n == 0 {
                break;
            }
            let Ok(v) = serde_json::from_str::<Value>(buf.trim()) else {
                continue;
            };
            if v.get("request_id").and_then(|x| x.as_i64()) == Some(id) {
                if let Some(err) = v.get("error").and_then(|x| x.as_str()) {
                    if err != "success" {
                        return Err(format!("mpv: {err}"));
                    }
                }
                return Ok(v.get("data").cloned().unwrap_or(Value::Null));
            }
        }
        Err("mpv IPC 超时".into())
    }

    pub fn load(&mut self, url: &str) -> Result<(), String> {
        self.send(json!({"command": ["loadfile", url, "replace"]}))
            .map(|_| ())
    }

    /// 取消/设置暂停。自动续播后必须显式取消暂停：
    /// keep-open 让 mpv 在结尾进入暂停态，此时 loadfile 新文件会继承暂停（表现为"跳了但不播"）。
    pub fn set_pause(&mut self, paused: bool) -> Result<(), String> {
        self.send(json!({"command": ["set_property", "pause", paused]}))
            .map(|_| ())
    }

    /// 音量（0~130）
    pub fn set_volume(&mut self, v: f64) -> Result<(), String> {
        let v = v.clamp(0.0, 130.0);
        self.send(json!({"command": ["set_property", "volume", v]}))
            .map(|_| ())
    }

    pub fn add_volume(&mut self, delta: f64) -> Result<(), String> {
        let cur = self.get_f64("volume").unwrap_or(100.0);
        self.set_volume(cur + delta)
    }

    pub fn get_volume(&mut self) -> f64 {
        self.get_f64("volume").unwrap_or(100.0)
    }

    /// 相对跳转（正数快进，负数快退）
    /// 追加到 mpv 自己的播放列表（预排下一首 → 上一首放完直接接上，真正无缝）
    pub fn append(&mut self, url: &str) -> Result<(), String> {
        self.send(json!({"command": ["loadfile", url, "append"]}))
            .map(|_| ())
    }

    /// 读整数属性（playlist-pos 之类）
    pub fn get_i64(&mut self, prop: &str) -> Option<i64> {
        self.get_f64(prop).map(|f| f as i64)
    }

    /// 绝对定位（断点续播用）
    pub fn seek_abs(&mut self, secs: f64) -> Result<(), String> {
        self.send(json!({"command": ["seek", secs, "absolute"]}))
            .map(|_| ())
    }

    pub fn seek(&mut self, secs: f64) -> Result<(), String> {
        self.send(json!({"command": ["seek", secs, "relative"]}))
            .map(|_| ())
    }

    /// 运行时打开 keep-open（新起的进程走启动参数，复用的进程走这里）
    pub fn set_keep_open(&mut self) -> Result<(), String> {
        self.send(json!({"command": ["set_property", "keep-open", "yes"]}))
            .map(|_| ())
    }

    /// 是否已播完（用于自动下一首）
    pub fn eof_reached(&mut self) -> bool {
        self.get_bool("eof-reached").unwrap_or(false)
    }

    pub fn toggle_pause(&mut self) -> Result<(), String> {
        self.send(json!({"command": ["cycle", "pause"]}))
            .map(|_| ())
    }

    pub fn stop(&mut self) -> Result<(), String> {
        self.send(json!({"command": ["stop"]})).map(|_| ())
    }

    pub fn get_f64(&mut self, prop: &str) -> Option<f64> {
        self.send(json!({"command": ["get_property", prop]}))
            .ok()
            .and_then(|v| v.as_f64())
    }

    pub fn get_bool(&mut self, prop: &str) -> Option<bool> {
        self.send(json!({"command": ["get_property", prop]}))
            .ok()
            .and_then(|v| v.as_bool())
    }
}

impl Drop for Mpv {
    fn drop(&mut self) {
        if let Some(c) = self.child.as_mut() {
            let _ = c.kill();
        }
    }
}
