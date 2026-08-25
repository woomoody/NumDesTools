"""Tests for dedupe grouping logic (wtbg.dedupe).

The grouping is pure: given a list of (filename, phash) pairs and a threshold,
return the set of filenames to move aside (keeping one per cluster). File I/O
and pHash computation live in the CLI command; only this decision is tested.
"""

from wtbg.dedupe import find_duplicates


def test_find_duplicates_empty():
    assert find_duplicates([], threshold=8) == set()


def test_find_duplicates_no_similar():
    # all hashes far apart → nothing to dedupe
    pairs = [
        ("a.png", "ffff0000ffff0000"),
        ("b.png", "00000000ffffffff"),
        ("c.png", "aaaaaaaa55555555"),
    ]
    assert find_duplicates(pairs, threshold=8) == set()


def test_find_duplicates_one_pair_keeps_first():
    # a and b are identical hashes → b (the later one) is moved, a kept
    pairs = [
        ("a.png", "abcdef0123456789"),
        ("b.png", "abcdef0123456789"),
    ]
    assert find_duplicates(pairs, threshold=8) == {"b.png"}


def test_find_duplicates_cluster_keeps_first_in_list_order():
    # three identical images → first is kept, other two moved
    pairs = [
        ("a.png", "1234567812345678"),
        ("b.png", "1234567812345678"),
        ("c.png", "1234567812345678"),
    ]
    assert find_duplicates(pairs, threshold=8) == {"b.png", "c.png"}


def test_find_duplicates_respects_threshold():
    # distance exactly == threshold → still considered similar (inclusive)
    pairs = [("a.png", "0000"), ("b.png", "0001")]  # distance 1
    assert find_duplicates(pairs, threshold=1) == {"b.png"}


def test_find_duplicates_two_separate_clusters():
    # two independent similar pairs — use long hashes so the two clusters
    # don't accidentally land within threshold of each other
    pairs = [
        ("a.png", "aaaa0000aaaa0000"),
        ("a2.png", "aaaa0000aaaa0000"),
        ("b.png", "0000bbbb0000bbbb"),
        ("b2.png", "0000bbbb0000bbbb"),
    ]
    assert find_duplicates(pairs, threshold=4) == {"a2.png", "b2.png"}


def test_find_duplicates_chain_clustering():
    # a~b, b~c, but a !~ c (transitivity through the middle). Union-Find:
    # all three end up in one cluster → keep a, move b and c.
    pairs = [
        ("a.png", "0000000000000000"),
        ("b.png", "0000000000000001"),  # distance 1 from a
        ("c.png", "0000000000000011"),  # distance 1 from b, 2 from a
    ]
    result = find_duplicates(pairs, threshold=1)
    assert result == {"b.png", "c.png"}


def test_find_duplicates_keeps_preferred_when_flagged():
    """When a filename is marked preferred, it's the one kept in its cluster
    even if it isn't first in the list."""
    pairs = [
        ("b.png", "abc"),
        ("a.png", "abc"),  # preferred
        ("c.png", "abc"),
    ]
    result = find_duplicates(pairs, threshold=8, keep_first=False, preferred={"a.png"})
    assert "a.png" not in result
    assert result == {"b.png", "c.png"}
