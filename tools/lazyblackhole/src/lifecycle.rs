use std::time::Duration;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LifecycleState {
    Growing,
    Stable,
    Annihilating,
    Exiting,
    Exited,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LifecycleEvent {
    None,
    BeginAnnihilation,
    Respawn,
    BeginExit,
    Exited,
}

pub struct Lifecycle {
    state: LifecycleState,
    grow_enabled: bool,
    initial_size: f32,
    maximum_size: f32,
    life_duration: Duration,
    annihilation_duration: Duration,
    elapsed: Duration,
}

impl Lifecycle {
    pub fn new(grow_enabled: bool, initial_size: f32, life_seconds: f32, maximum_size: f32) -> Self {
        Self {
            state: if grow_enabled { LifecycleState::Growing } else { LifecycleState::Stable },
            grow_enabled,
            initial_size: initial_size.clamp(0.01, maximum_size),
            maximum_size: maximum_size.clamp(0.01, 1.0),
            life_duration: Duration::from_secs_f32(life_seconds.max(0.01)),
            annihilation_duration: Duration::from_secs_f32(0.5),
            elapsed: Duration::ZERO,
        }
    }

    pub fn state(&self) -> LifecycleState { self.state }

    pub fn size(&self, _time_seconds: f32) -> f32 {
        match self.state {
            LifecycleState::Growing => {
                let t = (self.elapsed.as_secs_f32() / self.life_duration.as_secs_f32()).clamp(0.0, 1.0);
                self.initial_size + (self.maximum_size - self.initial_size) * t
            }
            LifecycleState::Stable => self.maximum_size,
            LifecycleState::Annihilating => {
                let t = (self.elapsed.as_secs_f32() / self.annihilation_duration.as_secs_f32()).clamp(0.0, 1.0);
                self.maximum_size * (1.0 - t)
            }
            LifecycleState::Exiting | LifecycleState::Exited => 0.0,
        }
    }

    pub fn advance(&mut self, seconds: f32) -> LifecycleEvent {
        if matches!(self.state, LifecycleState::Exited | LifecycleState::Stable) {
            return LifecycleEvent::None;
        }
        self.elapsed += Duration::from_secs_f32(seconds.max(0.0));
        match self.state {
            LifecycleState::Growing if self.elapsed >= self.life_duration => {
                self.state = LifecycleState::Annihilating;
                self.elapsed = Duration::ZERO;
                LifecycleEvent::BeginAnnihilation
            }
            LifecycleState::Annihilating if self.elapsed >= self.annihilation_duration => {
                self.state = if self.grow_enabled { LifecycleState::Growing } else { LifecycleState::Stable };
                self.elapsed = Duration::ZERO;
                LifecycleEvent::Respawn
            }
            LifecycleState::Exiting if self.elapsed >= self.annihilation_duration => {
                self.state = LifecycleState::Exited;
                LifecycleEvent::Exited
            }
            _ => LifecycleEvent::None,
        }
    }

    pub fn request_exit(&mut self) -> LifecycleEvent {
        if self.state == LifecycleState::Exited { return LifecycleEvent::None; }
        self.state = LifecycleState::Exiting;
        self.elapsed = Duration::ZERO;
        LifecycleEvent::BeginExit
    }
}
