mod terminal;
mod tui;

use std::{env, io, path::PathBuf};

fn main() {
    if let Err(error) = run() {
        eprintln!("lazyexport-tui: {error}");
        std::process::exit(1);
    }
}

fn run() -> io::Result<()> {
    configure_utf8_console();
    let repo = env::args_os()
        .nth(1)
        .map(PathBuf::from)
        .unwrap_or(env::current_dir()?);
    tui::run(repo)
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
