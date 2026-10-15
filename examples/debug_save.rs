use lazyxlsx::io::load_workbook;
use lazyxlsx::io::save_workbook;
use lazyxlsx::model::{CellAddress, CellChange};
use std::path::Path;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let input = Path::new(r"C:\M1Work\public\Excels\Tables\Item.xlsx");
    let output = Path::new(r"C:\Users\cent\AppData\Local\Temp\lazyxlsx-debug-output.xlsx");
    std::fs::copy(input, output)?;
    let model = load_workbook(output)?;
    save_workbook(
        output,
        &model,
        &[CellChange {
            sheet_index: 0,
            address: CellAddress { row: 4, col: 2 },
            before: String::new(),
            value: "lazyxlsx-debug".to_owned(),
        }],
    )?;
    println!("{}", output.display());
    Ok(())
}
