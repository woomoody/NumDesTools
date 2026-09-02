use lazyblackhole::lifecycle::{Lifecycle, LifecycleEvent, LifecycleState};

#[test]
fn growth_cycle_annihilates_and_respawns_without_exiting_renderer() {
    let mut state = Lifecycle::new(true, 0.15, 45.0, 0.5);
    assert_eq!(state.state(), LifecycleState::Growing);

    let event = state.advance(45.0);
    assert_eq!(event, LifecycleEvent::BeginAnnihilation);
    assert_eq!(state.state(), LifecycleState::Annihilating);

    let event = state.advance(0.5);
    assert_eq!(event, LifecycleEvent::Respawn);
    assert_eq!(state.state(), LifecycleState::Growing);
    assert!((state.size(0.0) - 0.15).abs() < f32::EPSILON);
}

#[test]
fn non_growth_cycle_does_not_auto_annihilate() {
    let mut state = Lifecycle::new(false, 0.15, 45.0, 0.5);
    assert_eq!(state.advance(100.0), LifecycleEvent::None);
    assert_eq!(state.state(), LifecycleState::Stable);
    assert!((state.size(100.0) - 0.5).abs() < f32::EPSILON);
}

#[test]
fn user_exit_is_terminal_and_not_respawned() {
    let mut state = Lifecycle::new(true, 0.15, 45.0, 0.5);
    assert_eq!(state.request_exit(), LifecycleEvent::BeginExit);
    assert_eq!(state.state(), LifecycleState::Exiting);
    assert_eq!(state.advance(0.5), LifecycleEvent::Exited);
    assert_eq!(state.state(), LifecycleState::Exited);
    assert_eq!(state.advance(100.0), LifecycleEvent::None);
    assert_eq!(state.state(), LifecycleState::Exited);
}
