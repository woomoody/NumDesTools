pub fn next_index(
    mode: i32,
    count: usize,
    current: Option<usize>,
    random_value: u32,
) -> Option<usize> {
    if count == 0 {
        return None;
    }
    match current {
        None => match mode {
            1 => Some(count - 1),
            2 => Some((random_value as usize) % count),
            _ => Some(0),
        },
        Some(current) if current >= count => Some(if mode == 1 { count - 1 } else { 0 }),
        Some(current) => match mode {
            1 => Some((current + count - 1) % count),
            2 => Some((random_value as usize) % count),
            _ => Some((current + 1) % count),
        },
    }
}
