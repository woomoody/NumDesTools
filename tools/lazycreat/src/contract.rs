use serde::{Deserialize, Serialize};
use std::{collections::BTreeMap, path::PathBuf};

#[derive(Debug, Clone, Copy, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "lowercase")]
pub enum AssetKind {
    Image,
    Video,
    Voice,
}

impl AssetKind {
    pub const ALL: [Self; 3] = [Self::Image, Self::Video, Self::Voice];

    pub const fn label(self) -> &'static str {
        match self {
            Self::Image => "image",
            Self::Video => "video",
            Self::Voice => "voice",
        }
    }
}

#[derive(Debug, Clone, Deserialize, Serialize, PartialEq)]
pub struct GenerateRequest {
    pub version: u8,
    pub kind: AssetKind,
    pub prompt: String,
    pub reference_images: Vec<PathBuf>,
    pub model: Option<String>,
    pub parameters: BTreeMap<String, String>,
    pub count: u8,
    pub output_dir: String,
}

impl GenerateRequest {
    pub fn from_form(form: &FormData) -> Self {
        let model = (!form.model.trim().is_empty()).then(|| form.model.trim().to_owned());
        Self {
            version: 1,
            kind: form.kind,
            prompt: form.prompt.trim().to_owned(),
            reference_images: form
                .attachments
                .iter()
                .filter(|path| !path.trim().is_empty())
                .map(|path| PathBuf::from(path.trim()))
                .collect(),
            model,
            parameters: form
                .parameters
                .split(',')
                .filter_map(|pair| pair.split_once('='))
                .map(|(key, value)| (key.trim().to_owned(), value.trim().to_owned()))
                .filter(|(key, _)| !key.is_empty())
                .collect(),
            count: form.count,
            output_dir: form.output_dir.trim().to_owned(),
        }
    }
}

#[derive(Debug, Clone)]
pub struct FormData {
    pub kind: AssetKind,
    pub prompt: String,
    pub attachments: Vec<String>,
    pub model: String,
    pub parameters: String,
    pub count: u8,
    pub output_dir: String,
}
