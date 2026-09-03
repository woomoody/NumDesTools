use lazyblackhole::atlas::{clip_rect, Rect};

#[test]
fn clips_virtual_desktop_output_to_atlas() {
    let result = clip_rect(
        Rect {
            x: 3840,
            y: -1068,
            width: 2160,
            height: 3840,
        },
        Rect {
            x: 0,
            y: -1068,
            width: 6000,
            height: 3840,
        },
    )
    .unwrap();
    assert_eq!(
        result.0,
        Rect {
            x: 0,
            y: 0,
            width: 2160,
            height: 3840
        }
    );
    assert_eq!(
        result.1,
        Rect {
            x: 3840,
            y: 0,
            width: 2160,
            height: 3840
        }
    );
}
