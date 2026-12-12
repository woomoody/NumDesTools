//! 键位与功能的**唯一真源**：帮助面板（`?`）和底部高频提示都从这张表生成，
//! 避免「文档里写的键位」和实现漂移。
//!
//! 规则：这里加/改一项，界面自动跟着变；`hot: Some("短标签")` 的会出现在底部提示行。

pub struct Binding {
    /// 按键显示（面向用户，如 `↑ ↓ ← →`）
    pub keys: &'static str,
    /// 中文说明（一句话，动词开头）
    pub what: &'static str,
    /// 高频项：`Some(短标签)` → 出现在底部提示行（标签要短，否则整行会被截断）
    pub hot: Option<&'static str>,
}

pub struct Group {
    pub title: &'static str,
    pub bindings: &'static [Binding],
}

pub const GROUPS: &[Group] = &[
    Group {
        title: "移动与浏览",
        bindings: &[
            Binding {
                keys: "↑ ↓ ← →",
                what: "移动光标",
                hot: Some("移动"),
            },
            Binding {
                keys: "PgUp / PgDn",
                what: "按可视行翻页",
                hot: None,
            },
            Binding {
                keys: "Ctrl+D / Ctrl+U",
                what: "整页数据翻页",
                hot: None,
            },
            Binding {
                keys: "Home / End",
                what: "本行行首 / 行尾（最后一个非空列）",
                hot: None,
            },
            Binding {
                keys: "Ctrl+Home / Ctrl+End",
                what: "跳到第一个 / 最后一个单元格",
                hot: None,
            },
            Binding {
                keys: "Ctrl+← / Ctrl+→",
                what: "跳到本行左边 / 右边第一个非空格",
                hot: None,
            },
            Binding {
                keys: "g / G",
                what: "跳到首行 / 末行",
                hot: None,
            },
            Binding {
                keys: "鼠标左键 / 滚轮",
                what: "点击选中 / 滚动行",
                hot: None,
            },
        ],
    },
    Group {
        title: "编辑",
        bindings: &[
            Binding {
                keys: "Enter",
                what: "编辑当前格 / 提交",
                hot: Some("编辑"),
            },
            Binding {
                keys: "Esc",
                what: "取消编辑（不写入）",
                hot: None,
            },
            Binding {
                keys: "← / →",
                what: "编辑态移动光标",
                hot: None,
            },
            Binding {
                keys: "Backspace / Delete",
                what: "删除字符",
                hot: None,
            },
            Binding {
                keys: "Ctrl+V",
                what: "粘贴多格 TSV（矩形区域，一次可撤销）",
                hot: None,
            },
            Binding {
                keys: "Ctrl+C",
                what: "复制当前格",
                hot: None,
            },
            Binding {
                keys: "Ctrl+Z / Ctrl+Y",
                what: "撤销 / 重做已提交的编辑",
                hot: None,
            },
            Binding {
                keys: ":filldown N",
                what: "把当前值向下填充 N 行（跳同值行）",
                hot: None,
            },
        ],
    },
    Group {
        title: "搜索与筛选（只改视图）",
        bindings: &[
            Binding {
                keys: "/ 或 Ctrl+F",
                what: "搜索（Enter 循环命中，Tab 切范围，Esc 退出）",
                hot: Some("搜索"),
            },
            Binding {
                keys: "n / N",
                what: "下一个 / 上一个命中（可跨表）",
                hot: None,
            },
            Binding {
                keys: "|",
                what: "按正则筛选当前列（大小写不敏感）",
                hot: Some("筛选"),
            },
            Binding {
                keys: "\\",
                what: "清除排序与筛选（不动数据）",
                hot: None,
            },
        ],
    },
    Group {
        title: "排序与列（只改视图）",
        bindings: &[
            Binding {
                keys: "[ / ]",
                what: "按当前列升序 / 降序",
                hot: None,
            },
            Binding {
                keys: "h / U",
                what: "隐藏当前列 / 取消全部隐藏",
                hot: None,
            },
            Binding {
                keys: "< / >",
                what: "当前列左移 / 右移一位",
                hot: None,
            },
            Binding {
                keys: "+ - / 0",
                what: "调列宽 / 恢复自适应（按文件记忆）",
                hot: None,
            },
            Binding {
                keys: "Ctrl+E",
                what: "导出当前视图为 TSV（含排序筛选；不是保存）",
                hot: None,
            },
        ],
    },
    Group {
        title: "工作表与分组",
        bindings: &[
            Binding {
                keys: "F10 或 :sheets",
                what: "工作表列表（Enter 切换，Esc 取消）",
                hot: None,
            },
            Binding {
                keys: "Tab / Shift+Tab",
                what: "切到下一张 / 上一张工作表",
                hot: None,
            },
            Binding {
                keys: ":sheet 序号|表名",
                what: "直接切表；:sheet close 关闭临时表",
                hot: None,
            },
            Binding {
                keys: "Shift+F",
                what: "按当前列分组计数（结果=只读临时表）",
                hot: None,
            },
            Binding {
                keys: ":group sum|min|max [值列]",
                what: "分组聚合（临时表不可编辑）",
                hot: None,
            },
            Binding {
                keys: "Shift+C",
                what: "表体检：空表头/重名表头/空行/空列",
                hot: None,
            },
            Binding {
                keys: "B",
                what: "谁的锅：追溯本格的 git 值变化链（面板里 ←/→ 左右平移、a 切整行/单列、Enter 打开那一版）",
                hot: None,
            },
        ],
    },
    Group {
        title: "冻结与显示",
        bindings: &[
            Binding {
                keys: "F6",
                what: "聚光灯：突出当前行/列",
                hot: None,
            },
            Binding {
                keys: "F7 / F8",
                what: "冻结到当前格 / 清除冻结",
                hot: None,
            },
            Binding {
                keys: "F9",
                what: "自动检测表头行并冻结（# / 类型 / 中文名 约定）",
                hot: None,
            },
        ],
    },
    Group {
        title: "文件与退出",
        bindings: &[
            Binding {
                keys: "Ctrl+Shift+S / Ctrl+S / :w",
                what: "保存为时间戳副本（原文件不动）",
                hot: Some("保存"),
            },
            Binding {
                keys: ":w! / :wq!",
                what: "原地覆盖源文件（显式才写）",
                hot: None,
            },
            Binding {
                keys: "Ctrl+O",
                what: "打开其它工作簿（递归选择器）",
                hot: None,
            },
            Binding {
                keys: ":git <版本>",
                what: "打开 git 历史里的那一版（如 :git HEAD~2）",
                hot: None,
            },
            Binding {
                keys: "q / Esc",
                what: "退出（有改动会先问）",
                hot: None,
            },
            Binding {
                keys: "确认框：1-4 / ↑↓ / j-k",
                what: "选择「另存为并退出 / 覆盖 / 放弃 / 返回」",
                hot: None,
            },
            Binding {
                keys: "确认框：Enter",
                what: "执行当前高亮项（另存为=同目录原名+时间戳）",
                hot: None,
            },
            Binding {
                keys: ":",
                what: "命令模式",
                hot: Some("命令"),
            },
            Binding {
                keys: "?",
                what: "本帮助面板",
                hot: None,
            },
        ],
    },
];

/// 底部提示行用的高频键（只取 hot 项，保持表格顺序）。
pub fn hot_hints(limit: usize) -> Vec<String> {
    let mut hints: Vec<String> = GROUPS
        .iter()
        .flat_map(|group| group.bindings.iter())
        .filter(|binding| binding.hot.is_some())
        .map(|binding| format!("{} {}", binding.keys, binding.hot.unwrap_or_default()))
        .collect();
    hints.truncate(limit);
    hints
}

/// 帮助面板的纯文本内容（测试与渲染共用，保证两者一致）。
pub fn help_lines() -> Vec<(bool, String)> {
    let mut lines: Vec<(bool, String)> = Vec::new();
    for group in GROUPS {
        lines.push((true, group.title.to_string()));
        for binding in group.bindings {
            lines.push((false, format!("  {:<22} {}", binding.keys, binding.what)));
        }
    }
    lines
}

#[cfg(test)]
mod tests {
    use super::{help_lines, hot_hints, GROUPS};

    #[test]
    fn every_group_has_bindings_and_chinese_text() {
        assert!(!GROUPS.is_empty(), "键位表不能为空");
        for group in GROUPS {
            assert!(!group.bindings.is_empty(), "分组 {} 没有键位", group.title);
            assert!(
                group.title.chars().any(|c| c > '\u{2e80}'),
                "分组标题要是中文: {}",
                group.title
            );
            for binding in group.bindings {
                assert!(
                    !binding.keys.trim().is_empty(),
                    "{} 里有空键位",
                    group.title
                );
                assert!(
                    binding.what.chars().any(|c| c > '\u{2e80}'),
                    "说明要是中文: {} {}",
                    binding.keys,
                    binding.what
                );
            }
        }
    }

    #[test]
    fn help_lines_cover_every_binding() {
        let lines = help_lines();
        for group in GROUPS {
            assert!(
                lines
                    .iter()
                    .any(|(is_title, text)| *is_title && text == group.title),
                "帮助面板少了分组 {}",
                group.title
            );
            for binding in group.bindings {
                assert!(
                    lines
                        .iter()
                        .any(|(_, text)| text.contains(binding.keys) && text.contains(binding.what)),
                    "帮助面板少了键位 {} / {}",
                    binding.keys,
                    binding.what
                );
            }
        }
    }

    #[test]
    fn hot_hints_are_a_subset_of_the_table() {
        let hints = hot_hints(6);
        assert!(!hints.is_empty(), "底部提示不能为空");
        assert!(hints.len() <= 6, "底部提示要限长");
        let all: Vec<String> = GROUPS
            .iter()
            .flat_map(|group| group.bindings.iter())
            .map(|binding| format!("{} {}", binding.keys, binding.hot.unwrap_or_default()))
            .collect();
        for hint in &hints {
            assert!(all.contains(hint), "底部提示必须来自键位表: {hint}");
        }
    }
}
