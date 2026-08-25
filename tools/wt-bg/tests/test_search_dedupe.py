"""Tests for search-time dedupe (wtbg.search.is_duplicate_of_library).

When a freshly-downloaded web image is too similar to one already in the
library, it should be rejected (file removed) so daily batches don't pile
up near-duplicates. The decision is pure given the new image's hash and the
set of existing hashes; the network I/O lives in search_pexels.
"""

from wtbg.search import is_duplicate_of_library


def test_is_duplicate_of_library_empty_library_is_not_dup():
    assert not is_duplicate_of_library("abc123", [], threshold=8)


def test_is_duplicate_of_library_identical_hash_is_dup():
    existing = ["abcdef0123456789"]
    assert is_duplicate_of_library("abcdef0123456789", existing, threshold=8)


def test_is_duplicate_of_library_close_hash_is_dup():
    existing = ["0000000000000000"]
    # differs in 2 bits → within threshold 8
    assert is_duplicate_of_library("0000000000000003", existing, threshold=8)


def test_is_duplicate_of_library_far_hash_not_dup():
    existing = ["0000000000000000"]
    # ff..ff vs 00..00 = 64 differing bits → far beyond threshold
    assert not is_duplicate_of_library("ffffffffffffffff", existing, threshold=8)


def test_is_duplicate_of_library_checks_all_existing():
    existing = ["aaaaaaaa00000000", "000000000000ffff"]
    # close to the second existing one
    assert is_duplicate_of_library("00000000000000ff", existing, threshold=8)
