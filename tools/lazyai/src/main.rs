use lazyai::{default_memory_export_path, default_registry_path, Project, Registry};
use std::collections::HashMap;
use std::env;
use std::fs;
use std::io;
use std::path::PathBuf;
use std::time::{SystemTime, UNIX_EPOCH};

fn main() {
    if let Err(error) = run(env::args().skip(1).collect()) {
        eprintln!("lazyai: {error}");
        std::process::exit(2);
    }
}

fn run(args: Vec<String>) -> io::Result<()> {
    let registry_path = default_registry_path();
    let command = args.first().map(String::as_str).unwrap_or("help");
    match command {
        "help" | "--help" | "-h" => print_help(),
        "init" => {
            let registry = Registry::load_from(&registry_path)?;
            registry.save_to(&registry_path)?;
            println!(
                "initialized {} ({} projects)",
                registry_path.display(),
                registry.projects.len()
            );
        }
        "list" => list_projects(&registry_path, args.iter().any(|arg| arg == "--json"))?,
        "show" => {
            let id = required_arg(&args, 1, "show <id>")?;
            let registry = Registry::load_from(&registry_path)?;
            let project = registry
                .get(id)
                .ok_or_else(|| io::Error::other(format!("unknown project id: {id}")))?;
            println!(
                "{}",
                serde_json::to_string_pretty(project).map_err(io::Error::other)?
            );
        }
        "add" => add_project(&registry_path, &args[1..])?,
        "update" => update_project(&registry_path, &args[1..])?,
        "remove" => remove_project(&registry_path, &args[1..])?,
        "check" => check_paths(&registry_path)?,
        "memory" => {
            let registry = Registry::load_from(&registry_path)?;
            print!("{}", registry.render_memory_markdown());
        }
        "export-memory" => export_memory(&registry_path, &args[1..])?,
        other => {
            return Err(io::Error::other(format!(
                "unknown command '{other}' (try: lazyai help)"
            )))
        }
    }
    Ok(())
}

fn required_arg<'a>(args: &'a [String], index: usize, usage: &str) -> io::Result<&'a str> {
    args.get(index)
        .map(String::as_str)
        .ok_or_else(|| io::Error::other(format!("missing argument; usage: lazyai {usage}")))
}

fn parse_flags(args: &[String]) -> io::Result<HashMap<String, Vec<String>>> {
    let mut flags: HashMap<String, Vec<String>> = HashMap::new();
    let mut index = 0;
    while index < args.len() {
        let key = &args[index];
        if !key.starts_with("--") {
            return Err(io::Error::other(format!("unexpected argument: {key}")));
        }
        if index + 1 >= args.len() || args[index + 1].starts_with("--") {
            return Err(io::Error::other(format!("{} needs a value", key)));
        }
        flags
            .entry(key.clone())
            .or_default()
            .push(args[index + 1].clone());
        index += 2;
    }
    Ok(flags)
}

fn one<'a>(flags: &'a HashMap<String, Vec<String>>, key: &str) -> Option<&'a str> {
    flags
        .get(key)
        .and_then(|values| values.last())
        .map(String::as_str)
}

fn all<'a>(flags: &'a HashMap<String, Vec<String>>, key: &str) -> Vec<&'a str> {
    flags
        .get(key)
        .into_iter()
        .flatten()
        .map(String::as_str)
        .collect()
}

fn parse_tags(flags: &HashMap<String, Vec<String>>) -> Vec<String> {
    all(flags, "--tag")
        .into_iter()
        .flat_map(|tag| tag.split(','))
        .map(str::trim)
        .filter(|tag| !tag.is_empty())
        .map(str::to_owned)
        .collect()
}

fn add_project(path: &std::path::Path, args: &[String]) -> io::Result<()> {
    let flags = parse_flags(args)?;
    let name = required_flag(&flags, "--name")?;
    let project = Project {
        id: one(&flags, "--id").map_or_else(|| slug(name), str::to_owned),
        name: name.to_owned(),
        path: required_flag(&flags, "--path")?.to_owned(),
        summary: required_flag(&flags, "--summary")?.to_owned(),
        tags: parse_tags(&flags),
        status: one(&flags, "--status").unwrap_or("active").to_owned(),
        updated_at: now_epoch().to_string(),
    };
    let mut registry = Registry::load_from(path)?;
    let id = project.id.clone();
    registry.add(project).map_err(io::Error::other)?;
    registry.save_to(path)?;
    println!("added {id} → {}", path.display());
    Ok(())
}

fn update_project(path: &std::path::Path, args: &[String]) -> io::Result<()> {
    let id = required_arg(args, 0, "update <id> [fields]")?;
    let flags = parse_flags(&args[1..])?;
    if flags.is_empty() {
        return Err(io::Error::other("provide at least one field to update"));
    }
    let mut registry = Registry::load_from(path)?;
    let project = registry
        .get_mut(id)
        .ok_or_else(|| io::Error::other(format!("unknown project id: {id}")))?;
    if let Some(value) = one(&flags, "--name") {
        project.name = value.to_owned();
    }
    if let Some(value) = one(&flags, "--path") {
        project.path = value.to_owned();
    }
    if let Some(value) = one(&flags, "--summary") {
        project.summary = value.to_owned();
    }
    if flags.contains_key("--tag") {
        project.tags = parse_tags(&flags);
    }
    if let Some(value) = one(&flags, "--status") {
        project.status = value.to_owned();
    }
    project.updated_at = now_epoch().to_string();
    project.validate().map_err(io::Error::other)?;
    registry.save_to(path)?;
    println!("updated {id} → {}", path.display());
    Ok(())
}

fn remove_project(path: &std::path::Path, args: &[String]) -> io::Result<()> {
    let id = required_arg(args, 0, "remove <id> --yes")?;
    if !args.iter().any(|arg| arg == "--yes") {
        return Err(io::Error::other("remove is destructive; repeat with --yes"));
    }
    let mut registry = Registry::load_from(path)?;
    if !registry.remove(id).map_err(io::Error::other)? {
        return Err(io::Error::other(format!("unknown project id: {id}")));
    }
    registry.save_to(path)?;
    println!("removed {id}");
    Ok(())
}

fn list_projects(path: &std::path::Path, json: bool) -> io::Result<()> {
    let registry = Registry::load_from(path)?;
    if json {
        println!(
            "{}",
            serde_json::to_string_pretty(&registry).map_err(io::Error::other)?
        );
        return Ok(());
    }
    println!("项目索引：{}", path.display());
    if registry.projects.is_empty() {
        println!("  暂无条目。用 lazyai add 添加一个项目；没有全盘自动扫描。 ");
        return Ok(());
    }
    println!("{:<22} {:<24} {:<40} 状态", "ID", "项目", "路径");
    for project in &registry.projects {
        println!(
            "{:<22} {:<24} {:<40} {}",
            truncate(&project.id, 21),
            truncate(&project.name, 23),
            truncate(&project.path, 39),
            project.status
        );
    }
    Ok(())
}

fn check_paths(path: &std::path::Path) -> io::Result<()> {
    let registry = Registry::load_from(path)?;
    if registry.projects.is_empty() {
        println!("registry empty: {}", path.display());
        return Ok(());
    }
    for (id, exists) in registry.verify_paths() {
        println!("{}\t{}", if exists { "OK" } else { "MISSING" }, id);
    }
    Ok(())
}

fn export_memory(registry_path: &std::path::Path, args: &[String]) -> io::Result<()> {
    let flags = parse_flags(args)?;
    let registry = Registry::load_from(registry_path)?;
    let contents = registry.render_memory_markdown();
    let output = one(&flags, "--out")
        .map(PathBuf::from)
        .unwrap_or_else(|| default_memory_export_path(registry_path));
    fs::write(&output, contents)?;
    println!(
        "exported {} (review, then ask Hermes to sync via memory tool)",
        output.display()
    );
    Ok(())
}

fn required_flag<'a>(flags: &'a HashMap<String, Vec<String>>, key: &str) -> io::Result<&'a str> {
    one(flags, key).ok_or_else(|| io::Error::other(format!("missing {key}")))
}

fn now_epoch() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs()
}

fn slug(name: &str) -> String {
    let mut output = String::new();
    let mut dash = false;
    for ch in name.chars() {
        if ch.is_ascii_alphanumeric() {
            output.push(ch.to_ascii_lowercase());
            dash = false;
        } else if !output.is_empty() && !dash {
            output.push('-');
            dash = true;
        }
    }
    while output.ends_with('-') {
        output.pop();
    }
    if output.is_empty() {
        format!("project-{}", now_epoch())
    } else {
        output
    }
}

fn truncate(value: &str, max_chars: usize) -> String {
    let mut chars = value.chars();
    let prefix: String = chars.by_ref().take(max_chars).collect();
    if chars.next().is_some() {
        format!("{prefix}…")
    } else {
        prefix
    }
}

fn print_help() {
    println!(
        "lazyai — curated AI-project index (does not crawl disks or edit Hermes memory directly)\n\n\
         Usage:\n\
           lazyai list [--json]\n\
           lazyai show <id>\n\
           lazyai add --name NAME --path PATH --summary TEXT [--id ID] [--tag TAG[,TAG...]] [--status active|archived]\n\
           lazyai update <id> [--name NAME] [--path PATH] [--summary TEXT] [--tag TAG[,TAG...]] [--status STATUS]\n\
           lazyai remove <id> --yes\n\
           lazyai check\n\
           lazyai memory\n\
           lazyai export-memory [--out PATH]\n\
           lazyai init\n\n\
         Registry: {} (override with LAZYAI_REGISTRY).\n\
         `memory` prints a reviewable digest; ask Hermes to sync it through the memory tool.",
        default_registry_path().display()
    );
}
