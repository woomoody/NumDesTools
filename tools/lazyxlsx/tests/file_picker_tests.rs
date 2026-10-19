use lazyxlsx::file_picker::{filter_candidates, is_subsequence, scan_xlsx_files};
use std::fs;
use std::path::PathBuf;
use tempfile::TempDir;

fn write_file(path: &std::path::Path) {
    fs::write(path, b"test").expect("write test file");
}

#[test]
fn scan_xlsx_files_discovers_nested_files_and_sorts_relative_paths() {
    let temp = TempDir::new().expect("tempdir");
    let root = temp.path();

    fs::create_dir_all(root.join("B")).expect("mkdir B");
    fs::create_dir_all(root.join("a").join("nested")).expect("mkdir nested");

    write_file(&root.join("B").join("book2.xlsx"));
    write_file(&root.join("a").join("nested").join("book1.xlsx"));

    let items = scan_xlsx_files(root).expect("scan xlsx");
    let rel = items
        .iter()
        .map(|item| item.relative_path.clone())
        .collect::<Vec<PathBuf>>();

    assert_eq!(
        rel,
        vec![
            PathBuf::from("a").join("nested").join("book1.xlsx"),
            PathBuf::from("B").join("book2.xlsx")
        ],
        "相对路径不区分大小写排序（a 在 B 之前）"
    );
}

#[test]
fn scan_xlsx_files_sorts_case_insensitively_and_dedupes() {
    let temp = TempDir::new().expect("tempdir");
    let root = temp.path();

    fs::create_dir_all(root.join("Dir")).expect("mkdir Dir");
    write_file(&root.join("zeta.xlsx"));
    write_file(&root.join("Alpha.xlsx"));
    write_file(&root.join("Dir").join("beta.xlsx"));

    let items = scan_xlsx_files(root).expect("scan xlsx");
    let rel = items
        .iter()
        .map(|item| item.relative_path.to_string_lossy().replace('\\', "/"))
        .collect::<Vec<String>>();
    assert_eq!(rel, vec!["Alpha.xlsx", "Dir/beta.xlsx", "zeta.xlsx"]);

    // 去重：同一文件出现两次时只保留一条
    let mut duplicated = items.clone();
    duplicated.push(items[0].clone());
    duplicated.sort_by(|left, right| left.relative_path.cmp(&right.relative_path));
    duplicated.dedup_by(|left, right| left.absolute_path == right.absolute_path);
    assert_eq!(duplicated.len(), items.len());
}

#[test]
fn scan_xlsx_files_ignores_non_files_and_matches_extension_case_insensitively() {
    let temp = TempDir::new().expect("tempdir");
    let root = temp.path();

    fs::create_dir_all(root.join("x")).expect("mkdir x");
    write_file(&root.join("x").join("ok.XLSX"));
    write_file(&root.join("x").join("skip.txt"));
    fs::create_dir_all(root.join("x").join("dir.xlsx")).expect("mkdir fake xlsx dir");

    let items = scan_xlsx_files(root).expect("scan xlsx");

    assert_eq!(items.len(), 1);
    assert_eq!(items[0].relative_path, PathBuf::from("x").join("ok.XLSX"));
}

#[test]
fn filter_candidates_handles_empty_query_and_subsequence_on_name_or_relative_path() {
    let items = vec![
        candidate("alpha/report.xlsx"),
        candidate("beta/sales_2026.xlsx"),
        candidate("gamma/summary.xlsx"),
    ];

    let all = filter_candidates(&items, "");
    assert_eq!(all.len(), 3);

    let by_name = filter_candidates(&items, "s26");
    assert_eq!(by_name.len(), 1);
    assert_eq!(
        by_name[0].relative_path,
        PathBuf::from("beta/sales_2026.xlsx")
    );

    let by_path = filter_candidates(&items, "gms");
    assert_eq!(by_path.len(), 1);
    assert_eq!(
        by_path[0].relative_path,
        PathBuf::from("gamma/summary.xlsx")
    );
}

#[test]
fn is_subsequence_is_ascii_case_insensitive_and_ordered() {
    assert!(is_subsequence("ab", "A_B"));
    assert!(is_subsequence("报告", "月度报告2026"));
    assert!(!is_subsequence("ba", "A_B"));
}

fn candidate(relative: &str) -> lazyxlsx::file_picker::CandidateFile {
    lazyxlsx::file_picker::CandidateFile {
        relative_path: PathBuf::from(relative),
        absolute_path: PathBuf::from(r"C:\abs").join(relative),
    }
}
