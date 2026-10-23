//! 响应式档位与区域计算：按终端尺寸（先高度后宽度）分档，带滞回避免拖动窗口闪烁。
//! 渲染里的几何布局也收在这里，ui.rs 只负责把 Widget 画到算好的 Rect 上。

use ratatui::layout::Rect;

#[derive(PartialEq, Eq, Clone, Copy, Debug)]
pub enum Tier {
    /// >=160x40：双栏 + 完整播放条（频谱/唱片都在）
    Wide,
    /// >=100x28：双栏 + 较小频谱
    Standard,
    /// ~80x24：单栏 Tab 切换来源/歌曲，播放条 2 行含单行歌词，无唱片/频谱
    Narrow,
    /// <60x12：只剩 1~2 行播放条
    Mini,
}

/// 档位滞回宽度（格）：越界后要再推这么多格才真的切档
const HYST: u16 = 3;

impl Tier {
    fn rank(self) -> u8 {
        match self {
            Tier::Mini => 0,
            Tier::Narrow => 1,
            Tier::Standard => 2,
            Tier::Wide => 3,
        }
    }

    fn fits(self, w: u16, h: u16) -> bool {
        match self {
            Tier::Wide => w >= 160 && h >= 40,
            Tier::Standard => w >= 100 && h >= 28,
            Tier::Narrow => w >= 80 && h >= 24,
            Tier::Mini => true,
        }
    }

    fn classify(w: u16, h: u16) -> Tier {
        if w >= 160 && h >= 40 {
            Tier::Wide
        } else if w >= 100 && h >= 28 {
            Tier::Standard
        } else if w >= 80 && h >= 24 {
            Tier::Narrow
        } else {
            Tier::Mini
        }
    }
}

/// 当前档位。`prev` 是上一帧的档位（用于滞回）。
pub fn layout_tier(w: u16, h: u16, prev: Option<Tier>) -> Tier {
    let now = Tier::classify(w, h);
    let Some(prev) = prev else { return now };
    if now == prev {
        return now;
    }
    if now.rank() > prev.rank() {
        // 升档：按名义阈值立即生效
        now
    } else if prev.fits(w.saturating_add(HYST), h.saturating_add(HYST)) {
        // 降档：还在边界 HYST 格内，先挺住，别跟着拖动一闪一闪
        prev
    } else {
        now
    }
}

/// 主视图（双栏）底部频谱行数：屏幕越高给越多
pub fn viz_height(h: u16) -> u16 {
    if h >= 30 {
        5
    } else if h >= 24 {
        3
    } else {
        1
    }
}

/// 播放模式底部频谱行数：窄/迷你档整个隐藏，否则随高度分档
pub fn playback_viz_height(h: u16, compact: bool) -> u16 {
    if compact {
        0
    } else if h >= 30 {
        7
    } else if h >= 22 {
        5
    } else {
        3
    }
}

/// 主视图左栏宽度：随终端宽一点（18~30 列），窄屏也不把歌单名截得太狠
pub fn left_col_width(w: u16) -> u16 {
    ((w as f32 * 0.22) as u16).clamp(18, 30)
}

/// 在 area 内居中放一个 w×h 的小框（弹出层用）
pub fn centered(area: Rect, w: u16, h: u16) -> Rect {
    let w = w.min(area.width);
    let h = h.min(area.height);
    Rect {
        x: area.x + (area.width.saturating_sub(w)) / 2,
        y: area.y + (area.height.saturating_sub(h)) / 2,
        width: w,
        height: h,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn classifies_without_prev() {
        assert_eq!(layout_tier(160, 40, None), Tier::Wide);
        assert_eq!(layout_tier(120, 30, None), Tier::Standard);
        assert_eq!(layout_tier(90, 26, None), Tier::Narrow);
        assert_eq!(layout_tier(79, 26, None), Tier::Mini);
    }

    #[test]
    fn height_takes_precedence_over_width() {
        // 宽够 160 但高不够 40 → 不是 Wide
        assert_eq!(layout_tier(200, 30, None), Tier::Standard);
        // 宽 120 高 20 → 连 Narrow 都不够（h<24）
        assert_eq!(layout_tier(120, 20, None), Tier::Mini);
    }

    #[test]
    fn hysteresis_delays_downgrade() {
        // 从 Wide 开始，缩到 158/157 还降不下去（滞回 3 格）
        assert_eq!(layout_tier(158, 40, Some(Tier::Wide)), Tier::Wide);
        assert_eq!(layout_tier(157, 40, Some(Tier::Wide)), Tier::Wide);
        // 再小 1 格（156）越过了滞回带
        assert_eq!(layout_tier(156, 40, Some(Tier::Wide)), Tier::Standard);
    }

    #[test]
    fn upgrade_takes_effect_immediately() {
        assert_eq!(layout_tier(160, 40, Some(Tier::Standard)), Tier::Wide);
        assert_eq!(layout_tier(100, 28, Some(Tier::Narrow)), Tier::Standard);
    }

    #[test]
    fn tiny_sizes_never_panic() {
        for (w, h) in [(10u16, 3u16), (1u16, 1u16), (0u16, 0u16)] {
            assert_eq!(layout_tier(w, h, Some(Tier::Wide)), Tier::Mini, "{w}x{h}");
            assert_eq!(layout_tier(w, h, None), Tier::Mini, "{w}x{h}");
        }
    }

    #[test]
    fn viz_height_scales_with_height() {
        assert_eq!(viz_height(30), 5);
        assert_eq!(viz_height(24), 3);
        assert_eq!(viz_height(23), 1);
        assert_eq!(viz_height(0), 1);
    }

    #[test]
    fn playback_viz_height_hidden_when_compact() {
        assert_eq!(playback_viz_height(40, true), 0);
        assert_eq!(playback_viz_height(40, false), 7);
        assert_eq!(playback_viz_height(22, false), 5);
        assert_eq!(playback_viz_height(21, false), 3);
    }

    #[test]
    fn left_col_width_clamps() {
        assert_eq!(left_col_width(80), 18);
        assert_eq!(left_col_width(160), 30);
        assert!(left_col_width(120) >= 18 && left_col_width(120) <= 30);
    }

    #[test]
    fn centered_clamps_to_area() {
        let area = Rect {
            x: 0,
            y: 0,
            width: 10,
            height: 6,
        };
        let c = centered(area, 4, 2);
        assert_eq!((c.x, c.y, c.width, c.height), (3, 2, 4, 2));
        // 比区域还大就退到区域本身，不越界
        let big = centered(area, 100, 100);
        assert_eq!((big.width, big.height), (10, 6));
    }
}
