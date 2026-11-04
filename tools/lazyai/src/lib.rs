use serde::{Deserialize, Serialize};
use std::collections::HashSet;
use std::fs;
use std::io;
use std::path::{Path, PathBuf};

pub const SCHEMA_VERSION: u32 = 1;

#[derive(Clone, Debug, Default, Deserialize, Serialize, PartialEq, Eq)]
pub struct Project {
    pub id: String,
    pub name: String,
    pub path: String,
    pub summary: String,
    #[serde(default)]
    pub tags: Vec<String>,
    #[serde(default = "default_status")]
    pub status: String,
    #[serde(default)]
    pub updated_at: String,
}

fn default_status() -> String {
    "active".to_string()
}

impl Project {
    pub fn validate(&self) -> Result<(), String> {
        for (label, value) in [
            ("id", self.id.as_str()),
            ("name", self.name.as_str()),
            ("path", self.path.as_str()),
            ("summary", self.summary.as_str()),
        ] {
            if value.trim().is_empty() {
                return Err(format!("project {label} must not be empty"));
            }
        }
        if self.id.chars().any(char::is_whitespace) {
            return Err("project id must not contain whitespace".into());
        }
        Ok(())
    }
}

#[derive(Clone, Debug, Deserialize, Serialize, PartialEq, Eq)]
pub struct Registry {
    #[serde(default = "default_schema_version")]
    pub schema_version: u32,
    #[serde(default)]
    pub projects: Vec<Project>,
}

fn default_schema_version() -> u32 {
    SCHEMA_VERSION
}

impl Default for Registry {
    fn default() -> Self {
        Self {
            schema_version: SCHEMA_VERSION,
            projects: Vec::new(),
        }
    }
}

impl Registry {
    pub fn load_from(path: &Path) -> io::Result<Self> {
        if !path.exists() {
            return Ok(Self::default());
        }
        let contents = fs::read_to_string(path)?;
        let registry: Self = serde_json::from_str(&contents).map_err(io::Error::other)?;
        registry.validate().map_err(io::Error::other)?;
        Ok(registry)
    }

    pub fn save_to(&self, path: &Path) -> io::Result<()> {
        self.validate().map_err(io::Error::other)?;
        let parent = path.parent().filter(|p| !p.as_os_str().is_empty());
        if let Some(parent) = parent {
            fs::create_dir_all(parent)?;
        }
        let temporary = path.with_extension(format!("json.tmp-{}", std::process::id()));
        let contents = serde_json::to_vec_pretty(self).map_err(io::Error::other)?;
        fs::write(&temporary, contents)?;
        fs::rename(&temporary, path)?;
        Ok(())
    }

    pub fn validate(&self) -> Result<(), String> {
        if self.schema_version != SCHEMA_VERSION {
            return Err(format!(
                "unsupported registry schema {}, expected {}",
                self.schema_version, SCHEMA_VERSION
            ));
        }
        let mut ids = HashSet::new();
        for project in &self.projects {
            project.validate()?;
            if !ids.insert(project.id.as_str()) {
                return Err(format!("duplicate project id: {}", project.id));
            }
        }
        Ok(())
    }

    pub fn get(&self, id: &str) -> Option<&Project> {
        self.projects.iter().find(|project| project.id == id)
    }

    pub fn get_mut(&mut self, id: &str) -> Option<&mut Project> {
        self.projects.iter_mut().find(|project| project.id == id)
    }

    pub fn add(&mut self, project: Project) -> Result<(), String> {
        project.validate()?;
        if self.get(&project.id).is_some() {
            return Err(format!("project id already exists: {}", project.id));
        }
        self.projects.push(project);
        self.projects.sort_by(|a, b| a.id.cmp(&b.id));
        Ok(())
    }

    pub fn remove(&mut self, id: &str) -> Result<bool, String> {
        let before = self.projects.len();
        self.projects.retain(|project| project.id != id);
        if self.projects.len() != before {
            return Ok(true);
        }
        Ok(false)
    }

    /// Produce a compact, reviewable Markdown digest. It does not write Hermes memory.
    pub fn render_memory_markdown(&self) -> String {
        let mut projects: Vec<&Project> = self
            .projects
            .iter()
            .filter(|project| !project.status.eq_ignore_ascii_case("archived"))
            .collect();
        projects.sort_by(|a, b| a.id.cmp(&b.id));
        let mut output = format!(
            "# AI project index\n\n{} active entries, maintained by `lazyai`.\n",
            projects.len()
        );
        for project in projects {
            let tags = if project.tags.is_empty() {
                String::new()
            } else {
                format!(" [{}]", project.tags.join(", "))
            };
            let summary = project.summary.replace(['\r', '\n'], " ");
            let path = project.path.replace('|', "\\|");
            output.push_str(&format!(
                "- **{}** (`{}`) — {}{}\n",
                project.name, path, summary, tags
            ));
        }
        output
    }

    pub fn verify_paths(&self) -> Vec<(String, bool)> {
        self.projects
            .iter()
            .map(|project| {
                let path = project.path.trim();
                let remote = path.starts_with("https://") || path.starts_with("http://");
                (project.id.clone(), remote || PathBuf::from(path).exists())
            })
            .collect()
    }
}

pub fn default_registry_path() -> PathBuf {
    if let Some(path) = std::env::var_os("LAZYAI_REGISTRY") {
        return PathBuf::from(path);
    }
    let home = std::env::var_os("HERMES_HOME")
        .or_else(|| std::env::var_os("USERPROFILE"))
        .or_else(|| std::env::var_os("HOME"))
        .map(PathBuf::from)
        .unwrap_or_else(|| PathBuf::from("."));
    if std::env::var_os("HERMES_HOME").is_some() {
        home.join("ai-projects.json")
    } else {
        home.join(".hermes").join("ai-projects.json")
    }
}

pub fn default_memory_export_path(registry_path: &Path) -> PathBuf {
    registry_path
        .parent()
        .unwrap_or_else(|| Path::new("."))
        .join("ai-projects-memory.md")
}
