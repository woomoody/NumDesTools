use std::{
    fs,
    path::PathBuf,
    process::Command,
    time::{SystemTime, UNIX_EPOCH},
};

#[test]
fn dump_loads_the_next_page_without_a_terminal() {
    let unique = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_nanos();
    let repo: PathBuf =
        std::env::temp_dir().join(format!("git-history-pages-{}-{unique}", std::process::id()));
    fs::create_dir(&repo).unwrap();
    let git = |args: &[&str]| {
        let status = Command::new("git")
            .current_dir(&repo)
            .args([
                "-c",
                "user.name=Fixture",
                "-c",
                "user.email=fixture@example.invalid",
                "-c",
                "commit.gpgsign=false",
            ])
            .args(args)
            .status()
            .unwrap();
        assert!(status.success(), "git fixture command failed");
    };
    git(&["init", "-q"]);
    for i in 0..32 {
        fs::write(repo.join("unrelated.txt"), format!("unrelated-noise-{i}\n")).unwrap();
        git(&["add", "unrelated.txt"]);
        git(&["commit", "-qm", &format!("unrelated {i}")]);
        fs::write(
            repo.join("fixture.txt"),
            format!("target-file-content-{i}\n"),
        )
        .unwrap();
        git(&["add", "fixture.txt"]);
        git(&["commit", "-qm", &format!("fixture {i}")]);
    }
    let output = Command::new(env!("CARGO_BIN_EXE_git-history"))
        .current_dir(&repo)
        .args(["history", "--dump", "fixture.txt"])
        .output()
        .unwrap();
    let parsed: Result<serde_json::Value, _> = serde_json::from_slice(&output.stdout);
    fs::remove_dir_all(&repo).unwrap();
    assert!(output.status.success(), "headless dump failed");
    let value = parsed.expect("valid JSON");
    let first = value["first_page"].as_array().unwrap();
    let next = value["next_page"].as_array().unwrap();
    assert_eq!(first.len(), 30);
    assert_eq!(next.len(), 2);
    assert!(
        first.iter().all(|a| next.iter().all(|b| a != b)),
        "pages must not overlap"
    );
}
