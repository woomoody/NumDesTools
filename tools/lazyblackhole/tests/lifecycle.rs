use lazyblackhole::lifecycle::{Lifecycle, LifecycleEvent};

#[test]
fn lifecycle_reaches_annihilation_and_respawns() {
    let mut life = Lifecycle::new(1.0, 0.5);
    assert_eq!(life.advance(0.8), LifecycleEvent::EnteredStable);
    assert_eq!(life.advance(1.0), LifecycleEvent::StartedAnnihilation);
    assert_eq!(life.advance(0.5), LifecycleEvent::Respawned);
}
