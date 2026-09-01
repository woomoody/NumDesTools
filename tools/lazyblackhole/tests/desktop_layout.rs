use lazyblackhole::desktop_layout::{DesktopRect, VirtualDesktopLayout};

#[test]
fn places_negative_origin_outputs_into_virtual_atlas() {
    let layout = VirtualDesktopLayout::new(
        vec![
            DesktopRect::new(3840, 0, 6034, 1234),
            DesktopRect::new(0, -1068, 1234, 1126),
        ],
    );

    assert_eq!(layout.origin(), (0, -1068));
    assert_eq!(layout.size(), (6034, 2302));
    assert_eq!(layout.slot(0).atlas_xy, (3840, 1068));
    assert_eq!(layout.slot(1).atlas_xy, (0, 0));
}

#[test]
fn ignores_empty_display_rects() {
    let layout = VirtualDesktopLayout::new(vec![
        DesktopRect::new(0, 0, 0, 100),
        DesktopRect::new(10, 20, 110, 120),
    ]);

    assert_eq!(layout.size(), (100, 100));
    assert_eq!(layout.slots().len(), 1);
}
