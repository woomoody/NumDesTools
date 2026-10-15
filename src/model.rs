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
        while self.cells.len() < self.rows {
            self.cells.push(vec![String::new(); self.cols]);
        }
        for row in &mut self.cells {
            if row.len() < self.cols {
                row.resize(self.cols, String::new());
            }
        }
        self.cells[address.row][address.col] = value;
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
    use super::CellAddress;

    #[test]
    fn a1_roundtrip() {
        let addr = CellAddress { row: 10, col: 27 };
        assert_eq!(addr.to_a1(), "AB11");
        assert_eq!(CellAddress::from_a1("AB11"), Some(addr));
    }
}