use std::fmt;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct WorkbookModel {
    pub sheets: Vec<SheetModel>,
    pub active_sheet_index: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetModel {
    pub name: String,
    pub rows: usize,
    pub cols: usize,
    pub cells: Vec<Vec<String>>,
    pub active_cell: Option<CellAddress>,
    pub top_left_cell: Option<CellAddress>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct CellAddress {
    pub row: usize,
    pub col: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellChange {
    pub sheet_index: usize,
    pub address: CellAddress,
    pub before: String,
    pub value: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellChangeBatch {
    pub changes: Vec<CellChange>,
    /// 该批次在表尾追加的行数：撤销时截断、重做时补回（0 = 普通单元格改动）
    pub appended_rows: usize,
}

impl WorkbookModel {
    pub fn sheet(&self, index: usize) -> Option<&SheetModel> {
        self.sheets.get(index)
    }

    pub fn sheet_mut(&mut self, index: usize) -> Option<&mut SheetModel> {
        self.sheets.get_mut(index)
    }
}

impl SheetModel {
    /// 懒加载空壳：行/列总数已知（来自 worksheet dimension），但还没有任何行被物化。
    pub fn new_lazy(
        name: String,
        rows: usize,
        cols: usize,
        active_cell: Option<CellAddress>,
        top_left_cell: Option<CellAddress>,
    ) -> Self {
        Self {
            name,
            rows,
            cols,
            cells: Vec::new(),
            active_cell,
            top_left_cell,
        }
    }

    /// 已物化的行数（懒加载下小于总行数 `rows`）。
    pub fn loaded_rows(&self) -> usize {
        self.cells.len()
    }

    /// 该行是否已经加载；未加载的行一律按空白处理。
    pub fn is_row_loaded(&self, row: usize) -> bool {
        row < self.cells.len()
    }

    /// 追加一批行（懒加载用）。行会补齐到 `cols` 宽度；超宽行按 `cols` 截断，
    /// 避免远列格式残留把内存撑爆；`rows` 至少覆盖已加载行数。
    pub fn push_rows(&mut self, mut rows: Vec<Vec<String>>) {
        for row in &mut rows {
            if self.cols > 0 && row.len() > self.cols {
                row.truncate(self.cols);
            }
            if row.len() < self.cols {
                row.resize(self.cols, String::new());
            }
        }
        self.cells.extend(rows);
        self.rows = self.rows.max(self.cells.len());
    }

    /// 表尾追加 `count` 个空行（宽度补齐到 `cols`）。
    pub fn append_blank_rows(&mut self, count: usize) {
        let at = self.rows;
        while self.cells.len() < at {
            self.cells.push(Vec::new());
        }
        for _ in 0..count {
            self.cells.push(vec![String::new(); self.cols]);
        }
        self.rows = at + count;
    }

    /// 去掉表尾 `count` 行（撤销追加行用）。
    pub fn truncate_tail_rows(&mut self, count: usize) {
        self.rows = self.rows.saturating_sub(count);
        self.cells.truncate(self.rows);
    }

    pub fn get(&self, address: CellAddress) -> Option<&str> {
        self.cells
            .get(address.row)
            .and_then(|r| r.get(address.col))
            .map(String::as_str)
    }

    pub fn set(&mut self, address: CellAddress, value: String) {
        if address.row >= self.rows {
            self.rows = address.row + 1;
        }
        if address.col >= self.cols {
            self.cols = address.col + 1;
        }
        // 只补齐到被编辑行；中间的空缺行保持零宽度（按空白读取），
        // 避免在懒加载的大表上跳到远处编辑时一次性分配整表。
        while self.cells.len() <= address.row {
            self.cells.push(Vec::new());
        }
        let row = &mut self.cells[address.row];
        if row.len() < self.cols {
            row.resize(self.cols, String::new());
        }
        row[address.col] = value;
    }
}

impl CellAddress {
    pub fn to_a1(self) -> String {
        format!("{}{}", column_to_name(self.col), self.row + 1)
    }

    pub fn from_a1(value: &str) -> Option<Self> {
        if value.is_empty() {
            return None;
        }
        let mut letters = String::new();
        let mut digits = String::new();
        for c in value.chars() {
            if c.is_ascii_alphabetic() {
                if !digits.is_empty() {
                    return None;
                }
                letters.push(c.to_ascii_uppercase());
            } else if c.is_ascii_digit() {
                digits.push(c);
            } else {
                return None;
            }
        }
        if letters.is_empty() || digits.is_empty() {
            return None;
        }
        let col = name_to_column(&letters)?;
        let row_num = digits.parse::<usize>().ok()?;
        if row_num == 0 {
            return None;
        }
        Some(Self {
            row: row_num - 1,
            col,
        })
    }
}

impl fmt::Display for CellAddress {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}", self.to_a1())
    }
}

fn column_to_name(mut index: usize) -> String {
    let mut out = String::new();
    loop {
        let rem = index % 26;
        out.insert(0, (b'A' + rem as u8) as char);
        if index < 26 {
            break;
        }
        index = (index / 26) - 1;
    }
    out
}

fn name_to_column(name: &str) -> Option<usize> {
    let mut col = 0usize;
    for ch in name.chars() {
        if !ch.is_ascii_alphabetic() {
            return None;
        }
        col = col.checked_mul(26)?;
        col = col.checked_add((ch as u8 - b'A' + 1) as usize)?;
    }
    col.checked_sub(1)
}

#[cfg(test)]
mod tests {
    use super::{CellAddress, SheetModel};

    #[test]
    fn a1_roundtrip() {
        let addr = CellAddress { row: 10, col: 27 };
        assert_eq!(addr.to_a1(), "AB11");
        assert_eq!(CellAddress::from_a1("AB11"), Some(addr));
    }

    #[test]
    fn lazy_sheet_reports_total_rows_but_treats_unloaded_rows_as_blank() {
        let sheet = SheetModel::new_lazy(String::from("Sheet1"), 200_000, 34, None, None);
        assert_eq!(sheet.rows, 200_000);
        assert_eq!(sheet.cols, 34);
        assert_eq!(sheet.loaded_rows(), 0);
        assert!(!sheet.is_row_loaded(0));
        assert_eq!(
            sheet.get(CellAddress {
                row: 199_999,
                col: 33
            }),
            None
        );
    }

    #[test]
    fn push_rows_extends_loaded_rows_and_pads_to_columns() {
        let mut sheet = SheetModel::new_lazy(String::from("Sheet1"), 100, 3, None, None);
        sheet.push_rows(vec![
            vec![String::from("a"), String::from("b")],
            vec![String::from("c")],
        ]);
        assert_eq!(sheet.loaded_rows(), 2);
        assert!(sheet.is_row_loaded(1));
        assert!(!sheet.is_row_loaded(2));
        assert_eq!(sheet.get(CellAddress { row: 0, col: 2 }), Some(""));
        assert_eq!(sheet.get(CellAddress { row: 1, col: 2 }), Some(""));
    }

    #[test]
    fn push_rows_truncates_runaway_row_widths() {
        let mut sheet = SheetModel::new_lazy(String::from("Sheet1"), 10, 3, None, None);
        // 模拟「远列格式残留」：行宽 20000 列，必须被截断到 dimension 宽度
        let mut wide = vec![String::new(); 20_000];
        wide[0] = String::from("keep");
        wide[19_999] = String::from("drop");
        sheet.push_rows(vec![wide]);
        assert_eq!(sheet.cells[0].len(), 3);
        assert_eq!(sheet.get(CellAddress { row: 0, col: 0 }), Some("keep"));
        assert_eq!(sheet.get(CellAddress { row: 0, col: 2 }), Some(""));
    }

    #[test]
    fn set_far_below_loaded_rows_does_not_materialize_the_whole_sheet() {
        let mut sheet = SheetModel::new_lazy(String::from("Sheet1"), 200_000, 5, None, None);
        sheet.set(
            CellAddress {
                row: 150_000,
                col: 0,
            },
            String::from("x"),
        );
        assert_eq!(sheet.cells.len(), 150_001);
        assert_eq!(
            sheet.get(CellAddress {
                row: 150_000,
                col: 0
            }),
            Some("x")
        );
        // 缺口行保持零宽度，按空白读取，不占用整表内存
        assert!(sheet.cells[149_999].is_empty());
        assert_eq!(
            sheet.get(CellAddress {
                row: 149_999,
                col: 4
            }),
            None
        );
    }
}
