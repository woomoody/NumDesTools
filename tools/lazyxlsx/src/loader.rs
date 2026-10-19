//! 后台表加载器：用流式读取把行分批送入 UI 线程，支持取消。
//!
//! 之所以放在 UI 线程外：Item.xlsx 这类大表（77k 行 × 85 列、260MB XML）
//! 用 calamine 全量物化要 ~80s，流式读取虽然首行 55ms，但整表仍要数秒到数十秒；
//! 放到后台线程后 TUI 可以先渲染首屏并逐批填充。

use crate::io::stream::{stream_sheet_rows_ex, StreamCaptures, StreamOptions};
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{channel, Receiver};
use std::sync::Arc;

/// 单批送入 UI 的行数：小到首屏够快，大到不淹没事件循环。
pub const CHUNK_ROWS: usize = 400;

/// 单表最多物化的行数上限（避免超大表吃满内存）。
pub const MAX_ROWS: usize = 300_000;

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum LoadUpdate {
    Rows {
        sheet_index: usize,
        start_row: usize,
        rows: Vec<Vec<String>>,
        /// 该表已送到最后一行（或被行数上限截断）。
        done: bool,
    },
    Failed {
        sheet_index: usize,
        message: String,
    },
    /// 该表里含公式的单元格（行, 列），在行流结束后送出一次。
    Formulas {
        sheet_index: usize,
        cells: Vec<(usize, usize)>,
    },
    /// 该表里需要按 numFmt 改写显示的单元格：((行, 列), 显示文本)。
    Displays {
        sheet_index: usize,
        entries: Vec<((usize, usize), String)>,
    },
}

pub struct SheetLoader {
    rx: Receiver<LoadUpdate>,
    cancel: Arc<AtomicBool>,
    sheet_index: usize,
    pub rows_received: usize,
    pub done: bool,
}

impl SheetLoader {
    /// 启动后台加载：`sheet_name` 必须与工作簿中的表名一致。
    /// `max_cols` 用 dimension 宽度限制每行宽度——某些工作簿含远列格式残留
    /// （例如引用到 XFD 列），不限制会把行宽撑到上万列并吃光内存（实测 35GB）。
    pub fn spawn(
        path: PathBuf,
        sheet_index: usize,
        sheet_name: String,
        max_cols: Option<usize>,
    ) -> Self {
        let (tx, rx) = channel();
        let cancel = Arc::new(AtomicBool::new(false));
        let cancel_worker = Arc::clone(&cancel);
        std::thread::spawn(move || {
            let mut batch: Vec<Vec<String>> = Vec::with_capacity(CHUNK_ROWS);
            let mut start_row = 0usize;
            let mut sent_any = false;
            let mut captures = StreamCaptures::default();
            let formats = crate::numfmt::NumberFormats::load(&path);
            let result = stream_sheet_rows_ex(
                &path,
                &sheet_name,
                &StreamOptions {
                    max_rows: Some(MAX_ROWS),
                    max_cols,
                },
                Some(&formats),
                &mut captures,
                |row, cells| {
                    if cancel_worker.load(Ordering::Relaxed) {
                        return false;
                    }
                    if batch.is_empty() {
                        start_row = row;
                    }
                    batch.push(cells);
                    if batch.len() >= CHUNK_ROWS {
                        let chunk = std::mem::take(&mut batch);
                        sent_any = true;
                        if tx
                            .send(LoadUpdate::Rows {
                                sheet_index,
                                start_row,
                                rows: chunk,
                                done: false,
                            })
                            .is_err()
                        {
                            return false;
                        }
                    }
                    true
                },
            );

            match result {
                Ok(_) => {
                    let _ = sent_any;
                    if !batch.is_empty() {
                        let chunk = std::mem::take(&mut batch);
                        let _ = tx.send(LoadUpdate::Rows {
                            sheet_index,
                            start_row,
                            rows: chunk,
                            done: false,
                        });
                    }
                    let _ = tx.send(LoadUpdate::Formulas {
                        sheet_index,
                        cells: std::mem::take(&mut captures.formulas),
                    });
                    let _ = tx.send(LoadUpdate::Displays {
                        sheet_index,
                        entries: std::mem::take(&mut captures.displays),
                    });
                    let _ = tx.send(LoadUpdate::Rows {
                        sheet_index,
                        start_row: 0,
                        rows: Vec::new(),
                        done: true,
                    });
                }
                Err(err) => {
                    let _ = tx.send(LoadUpdate::Failed {
                        sheet_index,
                        message: err.to_string(),
                    });
                }
            }
        });

        Self {
            rx,
            cancel,
            sheet_index,
            rows_received: 0,
            done: false,
        }
    }

    pub fn sheet_index(&self) -> usize {
        self.sheet_index
    }

    /// 非阻塞取出所有已到达的更新。
    pub fn poll(&mut self) -> Vec<LoadUpdate> {
        let mut updates = Vec::new();
        while let Ok(update) = self.rx.try_recv() {
            match &update {
                LoadUpdate::Rows { rows, done, .. } => {
                    self.rows_received += rows.len();
                    if *done {
                        self.done = true;
                    }
                }
                LoadUpdate::Failed { .. } => {
                    self.done = true;
                }
                LoadUpdate::Formulas { .. } => {}
                LoadUpdate::Displays { .. } => {}
            }
            updates.push(update);
        }
        updates
    }

    pub fn cancel(&self) {
        self.cancel.store(true, Ordering::Relaxed);
    }

    pub fn is_done(&self) -> bool {
        self.done
    }
}
