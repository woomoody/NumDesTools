use lazycreat_tui::contract::{AssetKind, FormData, GenerateRequest};
use std::path::PathBuf;

#[test]
fn request_serialization_preserves_multiple_attachments_without_backend() {
    let form = FormData {
        kind: AssetKind::Image,
        prompt: "test".to_owned(),
        attachments: vec!["C:/refs/a.png".to_owned(), "C:/refs/b.webp".to_owned()],
        model: "demo".to_owned(),
        parameters: "width=1024,steps=30".to_owned(),
        count: 1,
        output_dir: "C:/out".to_owned(),
    };

    let request = GenerateRequest::from_form(&form);
    let json = serde_json::to_string(&request).expect("request is serializable");
    let parsed: GenerateRequest = serde_json::from_str(&json).expect("request is parseable");

    assert_eq!(parsed.kind, AssetKind::Image);
    assert_eq!(
        parsed.reference_images,
        vec![
            PathBuf::from("C:/refs/a.png"),
            PathBuf::from("C:/refs/b.webp")
        ]
    );
    assert_eq!(parsed.parameters.get("steps"), Some(&"30".to_owned()));
}
