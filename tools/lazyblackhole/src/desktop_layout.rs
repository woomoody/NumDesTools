#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct DesktopRect {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

impl DesktopRect {
    pub const fn new(left: i32, top: i32, right: i32, bottom: i32) -> Self {
        Self { left, top, right, bottom }
    }

    pub const fn width(self) -> i32 { self.right - self.left }
    pub const fn height(self) -> i32 { self.bottom - self.top }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct AtlasSlot {
    pub rect: DesktopRect,
    pub atlas_xy: (u32, u32),
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VirtualDesktopLayout {
    origin: (i32, i32),
    size: (u32, u32),
    slots: Vec<AtlasSlot>,
}

impl VirtualDesktopLayout {
    pub fn new(rects: Vec<DesktopRect>) -> Self {
        let valid: Vec<_> = rects
            .into_iter()
            .filter(|r| r.width() > 0 && r.height() > 0)
            .collect();
        let left = valid.iter().map(|r| r.left).min().unwrap_or(0);
        let top = valid.iter().map(|r| r.top).min().unwrap_or(0);
        let right = valid.iter().map(|r| r.right).max().unwrap_or(left);
        let bottom = valid.iter().map(|r| r.bottom).max().unwrap_or(top);
        let slots = valid
            .into_iter()
            .map(|rect| AtlasSlot {
                rect,
                atlas_xy: ((rect.left - left) as u32, (rect.top - top) as u32),
            })
            .collect();
        Self {
            origin: (left, top),
            size: ((right - left).max(1) as u32, (bottom - top).max(1) as u32),
            slots,
        }
    }

    pub const fn origin(&self) -> (i32, i32) { self.origin }
    pub const fn size(&self) -> (u32, u32) { self.size }
    pub fn slots(&self) -> &[AtlasSlot] { &self.slots }
    pub fn slot(&self, index: usize) -> AtlasSlot { self.slots[index] }
}
