//! 流式读取基准：`cargo run --release --example bench_stream -- <file.xlsx> [sheet] [rows]`
//!
//! 打印「首行耗时 / 前 N 行耗时 / 总行数」，用于验收大表首屏指标（M1）。

use lazyxlsx::io::stream::{stream_sheet_rows, StreamOptions};
use std::path::Path;
use std::time::Instant;

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let path = args
        .first()
        .cloned()
        .unwrap_or_else(|| String::from(r"C:\M1Work\Public\Excels\Tables\Item.xlsx"));
    let sheet = args
        .get(1)
        .cloned()
        .unwrap_or_else(|| String::from("Sheet1"));
    let limit: Option<usize> = args
        .get(2)
        .and_then(|value| value.parse::<usize>().ok())
        .or(Some(200));

    let started = Instant::now();
    let mut first_row_at: Option<u128> = None;
    let mut rows = 0usize;
    let mut first_sample = String::new();
    let stats = stream_sheet_rows(
        Path::new(&path),
        &sheet,
        &StreamOptions {
            max_rows: limit,
            max_cols: None,
        },
        |index, cells| {
            if first_row_at.is_none() {
                first_row_at = Some(started.elapsed().as_millis());
                first_sample = cells
                    .iter()
                    .take(6)
                    .cloned()
                    .collect::<Vec<_>>()
                    .join(" | ");
            }
            rows += 1;
            let _ = index;
            true
        },
    )
    .expect("stream failed");
    let total = started.elapsed().as_millis();
    println!("file      : {path}");
    println!("sheet     : {sheet}");
    println!("first_row : {} ms", first_row_at.unwrap_or(0));
    println!("rows      : {rows} (truncated={})", stats.truncated);
    println!("elapsed   : {total} ms");
    println!("sample    : {first_sample}");
}
