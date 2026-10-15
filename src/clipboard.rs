use std::io::{self, Write};
use std::process::{Command, Stdio};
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
    #[error("clipboard process failed to start: {0}")]
    Io(#[from] io::Error),
    #[error("clipboard command failed: {0}")]
    Command(String),
    #[error("clipboard output was not valid UTF-8")]
    Utf8(#[from] std::string::FromUtf8Error),
}

#[derive(Debug, Default)]
pub struct SystemClipboard;

impl Clipboard for SystemClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        let mut child = Command::new("pwsh")
            .args([
                "-NoProfile",
                "-Command",
                "$text = [Console]::In.ReadToEnd(); Set-Clipboard -Value $text",
            ])
            .stdin(Stdio::piped())
            .stdout(Stdio::null())
            .stderr(Stdio::piped())
            .spawn()?;
        let mut stdin = child.stdin.take().ok_or_else(|| {
            ClipboardError::Command(String::from("failed to open PowerShell stdin"))
        })?;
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
        let output = Command::new("pwsh")
            .args(["-NoProfile", "-Command", "Get-Clipboard -Raw"])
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
    use super::strip_powershell_newline;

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
