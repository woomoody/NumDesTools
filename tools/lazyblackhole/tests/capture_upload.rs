use lazyblackhole::capture_upload::{plan_upload, rotate_bgra};

#[test]
fn clips_secondary_output_into_virtual_desktop_atlas() {
    assert_eq!(
        plan_upload(3840, -1068, 2160, 3840, 0, -1068, 6000, 3840),
        Some((0, 0, 2160, 3840, 3840, 0))
    );
}

#[test]
fn rotates_portrait_bgra_and_swaps_dimensions() {
    let pixels = vec![1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16];
    let (out, pitch, width, height) = rotate_bgra(&pixels, 8, 2, 2, 2);
    assert_eq!((pitch, width, height), (8, 2, 2));
    assert_eq!(out.len(), pixels.len());
}
