#include "preset_policy.h"

int NextPresetIndex(int mode, int count, int current, unsigned randomValue) {
    if (count <= 0) return -1;
    if (mode == 2) return static_cast<int>(randomValue % static_cast<unsigned>(count));
    if (current < 0 || current >= count) return mode == 1 ? count - 1 : 0;
    if (mode == 1) return (current + count - 1) % count;
    return (current + 1) % count;
}
