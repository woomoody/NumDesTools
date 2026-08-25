"""Find near-duplicate images by perceptual hash clustering.

Pure grouping logic — no I/O. The CLI command computes pHashes for the
library and calls find_duplicates() to decide which files to move aside.

Clustering uses Union-Find so transitive similarity chains merge into one
cluster (a~b, b~c → one cluster, even if a is far from c). Within each
cluster, one image is kept (the preferred one if flagged, else the first in
list order) and the rest are returned as duplicates to move aside.
"""

from __future__ import annotations
from wtbg.phash import hamming_distance


def find_duplicates(
    pairs: list[tuple[str, str]],
    threshold: int = 8,
    *,
    keep_first: bool = True,
    preferred: set[str] | None = None,
) -> set[str]:
    """Return the set of filenames that are duplicates (to move aside).

    Args:
        pairs: list of (filename, phash_hex). Order matters when
            keep_first=True (the first in a cluster is kept).
        threshold: max Hamming distance to count as similar (inclusive).
        keep_first: if True, keep the first-seen image in each cluster.
        preferred: if given, these filenames are kept over their cluster
            siblings regardless of order. Overrides keep_first.

    Returns: set of filenames to move aside (everything kept is NOT in it).
    """
    n = len(pairs)
    if n < 2:
        return set()

    parent = list(range(n))

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[ra] = rb

    # O(n^2) pairwise — fine for a few hundred wallpapers. Could use a
    # hash-bucket optimization if the library ever gets huge.
    for i in range(n):
        hi = pairs[i][1]
        for j in range(i + 1, n):
            if hamming_distance(hi, pairs[j][1]) <= threshold:
                union(i, j)

    # group by root
    clusters: dict[int, list[int]] = {}
    for i in range(n):
        clusters.setdefault(find(i), []).append(i)

    to_move: set[str] = set()
    for indices in clusters.values():
        if len(indices) < 2:
            continue
        # pick the keeper
        keeper_idx = _pick_keeper(indices, pairs, keep_first, preferred)
        for i in indices:
            if i != keeper_idx:
                to_move.add(pairs[i][0])
    return to_move


def _pick_keeper(
    indices: list[int],
    pairs: list[tuple[str, str]],
    keep_first: bool,
    preferred: set[str] | None,
) -> int:
    """Choose which index in a cluster to keep (not move aside)."""
    if preferred:
        for i in indices:
            if pairs[i][0] in preferred:
                return i
    if keep_first:
        return indices[0]
    return indices[0]
