#[derive(Debug, Clone, Copy, PartialEq)]
pub enum LifecycleState {
    Born,
    Stable,
    Annihilating,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum LifecycleEvent {
    None,
    EnteredStable,
    StartedAnnihilation,
    Respawned,
}

pub struct Lifecycle {
    state: LifecycleState,
    elapsed: f32,
    life_seconds: f32,
    annihilation_seconds: f32,
    born_seconds: f32,
}

impl Lifecycle {
    pub fn new(life_seconds: f32, annihilation_seconds: f32) -> Self {
        Self {
            state: LifecycleState::Born,
            elapsed: 0.0,
            life_seconds: life_seconds.max(0.1),
            annihilation_seconds: annihilation_seconds.max(0.01),
            born_seconds: 0.8,
        }
    }

    pub fn advance(&mut self, dt: f32) -> LifecycleEvent {
        self.elapsed += dt.max(0.0);
        match self.state {
            LifecycleState::Born if self.elapsed >= self.born_seconds => {
                self.elapsed -= self.born_seconds;
                self.state = LifecycleState::Stable;
                LifecycleEvent::EnteredStable
            }
            LifecycleState::Stable if self.elapsed >= self.life_seconds => {
                self.elapsed -= self.life_seconds;
                self.state = LifecycleState::Annihilating;
                LifecycleEvent::StartedAnnihilation
            }
            LifecycleState::Annihilating if self.elapsed >= self.annihilation_seconds => {
                self.elapsed -= self.annihilation_seconds;
                self.state = LifecycleState::Born;
                LifecycleEvent::Respawned
            }
            _ => LifecycleEvent::None,
        }
    }

    pub fn state(&self) -> LifecycleState {
        self.state
    }

    pub fn size_factor(&self) -> f32 {
        match self.state {
            LifecycleState::Born => (self.elapsed / self.born_seconds).clamp(0.01, 1.0),
            LifecycleState::Stable => 1.0,
            LifecycleState::Annihilating => {
                (1.0 - self.elapsed / self.annihilation_seconds).clamp(0.0, 1.0)
            }
        }
    }
}
