mod terminal;
mod tui;

use std::{env, io, path::PathBuf, process::Command};

fn main() {
    if let Err(error) = run() {
        eprintln!("lazycreat-tui: {error}");
        std::process::exit(1);
    }
}

fn run() -> io::Result<()> {
    configure_utf8_console();
    if env::args().any(|arg| arg == "--help" || arg == "-h") {
        println!("lazycreat-tui - browser-backend frontend\n\nThe backend receives a JSON request file only after confirmation.\nEnvironment: LAZYCREAT_OUTPUT_DIR, LAZYCREAT_BACKEND_COMMAND, LAZYCREAT_CDP_ENDPOINT, LAZYCREAT_CDP_PORT, CHROME_PATH, CHROME_PROFILE");
        return Ok(());
    }
    let output_dir = env::var_os("LAZYCREAT_OUTPUT_DIR")
        .map(PathBuf::from)
        .unwrap_or_else(|| PathBuf::from(r"C:\Users\cent\Documents\NumDesOutput\lazycreat"));
    ensure_browser()?;
    tui::run(output_dir)
}

fn ensure_browser() -> io::Result<()> {
    if env::var("LAZYCREAT_AUTO_BROWSER").is_ok_and(|value| value == "0") {
        return Ok(());
    }
    let project = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let status = Command::new("uv")
        .args([
            "run",
            "--project",
            project.to_str().unwrap_or_default(),
            "python",
            "-m",
            "lazycreat.cli",
            "doctor",
        ])
        .status()?;
    if status.success() {
        Ok(())
    } else {
        Err(io::Error::other("无法启动或连接 lazycreat 专用 Chrome"))
    }
}

fn configure_utf8_console() {
    env::set_var("LESSCHARSET", "utf-8");
    #[cfg(windows)]
    {
        let _ = std::process::Command::new("cmd")
            .args(["/d", "/c", "chcp 65001 > nul"])
            .status();
    }
}
