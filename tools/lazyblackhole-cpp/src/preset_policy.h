#pragma once

// Select the next preset when a blackhole life cycle respawns.
// mode: 0=forward, 1=reverse, 2=random.
int NextPresetIndex(int mode, int count, int current, unsigned randomValue);
