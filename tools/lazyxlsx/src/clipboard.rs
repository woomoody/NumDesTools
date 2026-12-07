use std::io::{self, Write};
use std::process::{Command, Stdio};
#[cfg(windows)]
use std::{os::windows::process::CommandExt, path::PathBuf};
use thiserror::Error;

pub trait Clipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError>;
    fn get_text(&mut self) -> Result<String, ClipboardError>;
}

pub fn parse_tsv(text: &str) -> Vec<Vec<String>> {
    let normalized = text
        .strip_suffix("\r\n")
        .or_else(|| text.strip_suffix('\n'))
        .unwrap_or(text);
    let mut rows: Vec<Vec<String>> = normalized
        .split('\n')
        .map(|line| line.strip_suffix('\r').unwrap_or(line))
        .map(|line| line.split('\t').map(str::to_owned).collect())
        .collect();
    let width = rows.iter().map(Vec::len).max().unwrap_or(0);
    for row in &mut rows {
        row.resize(width, String::new());
    }
    rows
}

#[derive(Debug, Error)]
pub enum ClipboardError {
    #[error("剪贴板进程启动失败：{0}")]
    Io(#[from] io::Error),
    #[error("剪贴板命令执行失败：{0}")]
    Command(String),
    #[error("剪贴板输出不是合法 UTF-8")]
    Utf8(#[from] std::string::FromUtf8Error),
}

#[derive(Debug, Default)]
pub struct SystemClipboard;

#[cfg(windows)]
fn powershell_command() -> Command {
    let executable = {
        let mut candidates = Vec::new();
        if let Some(local_app_data) = std::env::var_os("LOCALAPPDATA") {
            let apps = PathBuf::from(local_app_data).join("Microsoft/WindowsApps");
            candidates.push(apps.join("Microsoft.PowerShell_8wekyb3d8bbwe/pwsh.exe"));
            candidates.push(apps.join("pwsh.exe"));
        }
        if let Some(program_files) = std::env::var_os("ProgramFiles") {
            candidates.push(PathBuf::from(program_files).join("PowerShell/7/pwsh.exe"));
        }
        if let Some(path) = std::env::var_os("PATH") {
            candidates.extend(std::env::split_paths(&path).map(|dir| dir.join("pwsh.exe")));
        }
        if let Some(system_root) = std::env::var_os("SystemRoot") {
            candidates.push(
                PathBuf::from(system_root).join("System32/WindowsPowerShell/v1.0/powershell.exe"),
            );
        }
        candidates
            .into_iter()
            .find(|candidate| candidate.is_file())
            .unwrap_or_else(|| PathBuf::from("pwsh"))
    };
    let mut command = Command::new(executable);
    command.creation_flags(0x0800_0000); // CREATE_NO_WINDOW
    command
}

#[cfg(not(windows))]
fn powershell_command() -> Command {
    Command::new("pwsh")
}

impl Clipboard for SystemClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        let mut child = powershell_command()
            .args([
                "-NoProfile",
                "-Command",
                "[Console]::InputEncoding=[System.Text.UTF8Encoding]::new($false); $text = [Console]::In.ReadToEnd(); Set-Clipboard -Value $text",
            ])
            .stdin(Stdio::piped())
            .stdout(Stdio::null())
            .stderr(Stdio::piped())
            .spawn()?;
        let mut stdin = child
            .stdin
            .take()
            .ok_or_else(|| ClipboardError::Command(String::from("无法打开 PowerShell 标准输入")))?;
        stdin.write_all(text.as_bytes())?;
        drop(stdin);
        let output = child.wait_with_output()?;
        if output.status.success() {
            return Ok(());
        }
        Err(ClipboardError::Command(
            String::from_utf8_lossy(&output.stderr).trim().to_owned(),
        ))
    }

    fn get_text(&mut self) -> Result<String, ClipboardError> {
        let output = powershell_command()
            .args([
                "-NoProfile",
                "-Command",
                "[Console]::OutputEncoding=[System.Text.UTF8Encoding]::new($false); Get-Clipboard -Raw",
            ])
            .output()?;
        if !output.status.success() {
            return Err(ClipboardError::Command(
                String::from_utf8_lossy(&output.stderr).trim().to_owned(),
            ));
        }
        Ok(strip_powershell_newline(String::from_utf8(output.stdout)?))
    }
}

fn strip_powershell_newline(mut output: String) -> String {
    if output.ends_with("\r\n") {
        output.truncate(output.len() - 2);
    } else if output.ends_with('\n') {
        output.pop();
    }
    output
}

#[cfg(test)]
mod tests {
    #[cfg(windows)]
    use super::powershell_command;
    use super::strip_powershell_newline;
    #[cfg(windows)]
    use std::process::Command;

    #[cfg(windows)]
    #[test]
    fn powershell_starts_without_pwsh_on_path() {
        const CHILD_FLAG: &str = "LAZYXLSX_TEST_RESTRICTED_POWERSHELL_PATH";
        if std::env::var_os(CHILD_FLAG).is_some() {
            let output = powershell_command()
                .args([
                    "-NoProfile",
                    "-Command",
                    "[Console]::OutputEncoding=[System.Text.UTF8Encoding]::new($false); [Console]::Out.Write('兼容')",
                ])
                .output()
                .expect("PowerShell should start even when pwsh is not on PATH");
            assert!(output.status.success(), "PowerShell command failed");
            assert_eq!(String::from_utf8(output.stdout).unwrap(), "兼容");
            return;
        }

        let system_dir = std::path::PathBuf::from(
            std::env::var_os("SystemRoot").unwrap_or_else(|| "C:\\Windows".into()),
        )
        .join("System32");
        let child = Command::new(std::env::current_exe().unwrap())
            .args([
                "--exact",
                "clipboard::tests::powershell_starts_without_pwsh_on_path",
                "--nocapture",
            ])
            .env("PATH", system_dir)
            .env(CHILD_FLAG, "1")
            .output()
            .expect("restricted-PATH test process should start");
        assert!(
            child.status.success(),
            "restricted-PATH subprocess failed: {} {}",
            String::from_utf8_lossy(&child.stdout),
            String::from_utf8_lossy(&child.stderr)
        );
        assert!(String::from_utf8_lossy(&child.stdout).contains("running 1 test"));
    }

    #[cfg(windows)]
    #[test]
    fn builtin_powershell_preserves_utf8_without_touching_clipboard() {
        use std::io::Write;
        use std::process::Stdio;

        const CHILD_FLAG: &str = "LAZYXLSX_TEST_BUILTIN_POWERSHELL";
        if std::env::var_os(CHILD_FLAG).is_some() {
            let mut child = powershell_command()
                .args([
                    "-NoProfile",
                    "-Command",
                    "[Console]::InputEncoding=[System.Text.UTF8Encoding]::new($false); [Console]::OutputEncoding=[System.Text.UTF8Encoding]::new($false); [Console]::Out.Write($PSVersionTable.PSVersion.Major.ToString()+':'+[Console]::In.ReadToEnd())",
                ])
                .stdin(Stdio::piped())
                .stdout(Stdio::piped())
                .spawn()
                .expect("built-in PowerShell should start without pwsh");
            child
                .stdin
                .take()
                .unwrap()
                .write_all("中文\t测试".as_bytes())
                .unwrap();
            let output = child.wait_with_output().unwrap();
            assert!(output.status.success());
            assert_eq!(String::from_utf8(output.stdout).unwrap(), "5:中文\t测试");
            return;
        }

        let system_dir = std::path::PathBuf::from(
            std::env::var_os("SystemRoot").unwrap_or_else(|| "C:\\Windows".into()),
        )
        .join("System32");
        let child = Command::new(std::env::current_exe().unwrap())
            .args([
                "--exact",
                "clipboard::tests::builtin_powershell_preserves_utf8_without_touching_clipboard",
                "--nocapture",
            ])
            .env("PATH", system_dir)
            .env_remove("LOCALAPPDATA")
            .env_remove("ProgramFiles")
            .env(CHILD_FLAG, "1")
            .output()
            .expect("built-in fallback test should start");
        assert!(
            child.status.success(),
            "built-in fallback subprocess failed: {} {}",
            String::from_utf8_lossy(&child.stdout),
            String::from_utf8_lossy(&child.stderr)
        );
        assert!(String::from_utf8_lossy(&child.stdout).contains("running 1 test"));
    }

    #[test]
    fn strips_only_the_powershell_transport_newline() {
        assert_eq!(strip_powershell_newline(String::from("value\r\n")), "value");
        assert_eq!(
            strip_powershell_newline(String::from("line\nnext\n")),
            "line\nnext"
        );
    }

    #[test]
    fn preserves_empty_and_non_newline_clipboard_text() {
        assert_eq!(strip_powershell_newline(String::new()), "");
        assert_eq!(strip_powershell_newline(String::from("value")), "value");
    }
}
