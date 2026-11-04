use lazyai::{Project, Registry};
use std::path::PathBuf;
use std::time::{SystemTime, UNIX_EPOCH};

fn temp_file(label: &str) -> PathBuf {
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .expect("clock")
        .as_nanos();
    std::env::temp_dir().join(format!(
        "lazyai-{label}-{}-{nonce}.json",
        std::process::id()
    ))
}

fn project(id: &str, status: &str) -> Project {
    Project {
        id: id.into(),
        name: format!("项目 {id}"),
        path: format!(r"C:\Projects\{id}"),
        summary: "AI-assisted project summary.".into(),
        tags: vec!["ai".into(), "local".into()],
        status: status.into(),
        updated_at: "2026-11-03".into(),
    }
}

#[test]
fn registry_round_trips_chinese_paths_and_summaries() {
    let path = temp_file("roundtrip");
    let mut registry = Registry::default();
    registry
        .add(project("dreamx", "active"))
        .expect("add project");
    registry.save_to(&path).expect("save registry");

    let loaded = Registry::load_from(&path).expect("load registry");
    let dreamx = loaded.get("dreamx").expect("project should be present");
    assert_eq!(dreamx.name, "项目 dreamx");
    assert_eq!(dreamx.path, r"C:\Projects\dreamx");
    assert_eq!(dreamx.summary, "AI-assisted project summary.");

    let mut updated = loaded;
    updated.get_mut("dreamx").expect("project").summary = "new summary".into();
    updated.save_to(&path).expect("replace existing registry");
    assert_eq!(
        Registry::load_from(&path)
            .expect("reload updated registry")
            .get("dreamx")
            .expect("project")
            .summary,
        "new summary"
    );

    std::fs::remove_file(path).expect("cleanup temp registry");
}

#[test]
fn registry_rejects_duplicate_ids_and_can_remove_a_project() {
    let mut registry = Registry::default();
    registry.add(project("ccgk", "active")).expect("first add");
    assert!(registry.add(project("ccgk", "active")).is_err());
    assert!(registry.remove("ccgk").expect("remove existing"));
    assert!(registry.get("ccgk").is_none());
    assert!(!registry.remove("ccgk").expect("remove missing"));
}

#[test]
fn memory_export_lists_active_projects_but_omits_archived_ones() {
    let mut registry = Registry::default();
    registry.add(project("ccds", "active")).expect("add active");
    registry
        .add(project("old-prototype", "archived"))
        .expect("add archived");

    let output = registry.render_memory_markdown();
    assert!(output.contains("C:\\Projects\\ccds"));
    assert!(output.contains("AI-assisted project summary"));
    assert!(!output.contains("summary.."));
    assert!(!output.contains("C:\\Projects\\old-prototype"));
}
