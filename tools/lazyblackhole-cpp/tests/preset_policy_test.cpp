#include "../src/preset_policy.h"
#include <cassert>

int main() {
    assert(NextPresetIndex(0, 4, -1, 0) == 0);
    assert(NextPresetIndex(0, 4, 0, 0) == 1);
    assert(NextPresetIndex(0, 4, 3, 0) == 0);

    assert(NextPresetIndex(1, 4, -1, 0) == 3);
    assert(NextPresetIndex(1, 4, 3, 0) == 2);
    assert(NextPresetIndex(1, 4, 0, 0) == 3);

    assert(NextPresetIndex(2, 4, -1, 2) == 2);
    assert(NextPresetIndex(2, 4, 0, 3) == 3);
    assert(NextPresetIndex(2, 4, 3, 0) == 0);

    assert(NextPresetIndex(0, 0, 0, 0) == -1);
    return 0;
}
