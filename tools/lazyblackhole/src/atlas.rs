#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Rect {
    pub x: i32,
    pub y: i32,
    pub width: i32,
    pub height: i32,
}

pub fn clip_rect(output: Rect, atlas: Rect) -> Option<(Rect, Rect)> {
    let left = output.x.max(atlas.x);
    let top = output.y.max(atlas.y);
    let right = (output.x + output.width).min(atlas.x + atlas.width);
    let bottom = (output.y + output.height).min(atlas.y + atlas.height);
    if right <= left || bottom <= top {
        return None;
    }
    Some((
        Rect {
            x: left - output.x,
            y: top - output.y,
            width: right - left,
            height: bottom - top,
        },
        Rect {
            x: left - atlas.x,
            y: top - atlas.y,
            width: right - left,
            height: bottom - top,
        },
    ))
}
