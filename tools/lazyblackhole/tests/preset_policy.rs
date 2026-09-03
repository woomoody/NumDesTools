use lazyblackhole::preset_policy::next_index;

#[test]
fn forward_cycles_after_the_last_preset() {
    assert_eq!(next_index(0, 4, None, 0), Some(0));
    assert_eq!(next_index(0, 4, Some(0), 0), Some(1));
    assert_eq!(next_index(0, 4, Some(3), 0), Some(0));
}

#[test]
fn reverse_cycles_before_the_first_preset() {
    assert_eq!(next_index(1, 4, None, 0), Some(3));
    assert_eq!(next_index(1, 4, Some(3), 0), Some(2));
    assert_eq!(next_index(1, 4, Some(0), 0), Some(3));
}

#[test]
fn random_uses_the_supplied_deterministic_value() {
    assert_eq!(next_index(2, 4, None, 2), Some(2));
    assert_eq!(next_index(2, 4, Some(0), 7), Some(3));
}

#[test]
fn empty_preset_list_has_no_next_index() {
    assert_eq!(next_index(0, 0, Some(0), 0), None);
}
