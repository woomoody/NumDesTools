use crossterm::event;
use crossterm::terminal::{disable_raw_mode, enable_raw_mode};
use std::time::Duration;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    enable_raw_mode()?;
    println!("READY");
    if event::poll(Duration::from_secs(15))? {
        println!("EVENT={:?}", event::read()?);
    } else {
        println!("TIMEOUT");
    }
    disable_raw_mode()?;
    Ok(())
}
