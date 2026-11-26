"""Windows Terminal background rotation engine — core, testable, no I/O.

Rotation model: a randomly shuffled queue of the active (non-excluded) images.
Each cycle plays through the queue with no repeats; when it empties, a fresh
random queue is built (daily new batch first, then the rest, each shuffled).
Each image has a ``score`` (0-4, starts 2): skip -1, like (heart) +1 cap 4.
score 0 = excluded (never shown, tags excluded from taste). Score also feeds
the taste summary as tag weight (higher score = more weight in search/gen).
"""

from __future__ import annotations
import random
from typing import Iterable


class RotationEngine:
    """Picks the next background image from a library, learning from skips.

    Pure: callers feed the current library image ids + a persisted state dict,
    and persist ``to_state()`` back to disk between runs.
    """

    _DEFAULT_SCORE = 2
    _MAX_SCORE = 4

    _DEFAULTS = {
        "last_shown": -1,
        "shown_count": 0,
        "excluded": False,
        "is_new": False,
        "pending": False,
        "score": _DEFAULT_SCORE,
        "tags": [],
    }

    def __init__(self, state: dict, image_ids: Iterable[str]):
        self._state = state
        self.image_ids = list(image_ids)
        self._ensure()

    def _ensure(self) -> None:
        imgs = self._state.setdefault("images", {})
        self._state.setdefault("queue", [])
        for iid in self.image_ids:
            entry = imgs.setdefault(iid, {})
            if "score" not in entry:
                # ponytail: migrate legacy like_count/skip_count → single score.
                # old like_count was 0/1-ish (+1), skip_count was 0..N (−1 each).
                old_like = 1 if entry.get("like_count", 0) > 0 else 0
                old_skip = entry.get("skip_count", 0)
                entry["score"] = max(
                    0, min(self._MAX_SCORE, self._DEFAULT_SCORE + old_like - old_skip)
                )
            if entry.get("excluded"):
                entry["score"] = 0
            for k, v in self._DEFAULTS.items():
                entry.setdefault(k, v)

    def _seq(self) -> int:
        return self._state.get("seq", 0)

    def pick_next(self) -> str | None:
        imgs = self._state["images"]
        active = [
            i
            for i in self.image_ids
            if not imgs[i]["excluded"]
            and imgs[i]["score"] > 0
            and not imgs[i].get("pending", False)
        ]
        if not active:
            return None
        active_set = set(active)
        queue = [i for i in self._state.get("queue", []) if i in active_set]
        if not queue:
            # 5-tier shuffle by score: 新图 → 满分(4) → 3 → 2 → 1
            tier_new = [i for i in active if imgs[i]["is_new"]]
            tiers = [
                [
                    i
                    for i in active
                    if not imgs[i]["is_new"] and imgs[i]["score"] == score
                ]
                for score in (self._MAX_SCORE, 3, 2, 1)
            ]
            for t in (tier_new, *tiers):
                random.shuffle(t)
            queue = tier_new + [i for tier in tiers for i in tier]
        self._state["queue"] = queue
        return queue[0]

    def record_shown(self, image_id: str) -> None:
        s = self._state["images"][image_id]
        s["shown_count"] += 1
        s["is_new"] = False
        queue = self._state.get("queue", [])
        if queue and queue[0] == image_id:
            queue = queue[1:]
        elif image_id in queue:
            queue = [i for i in queue if i != image_id]
        self._state["queue"] = queue
        s["last_shown"] = self._seq()
        self._state["seq"] = self._seq() + 1

    def record_skip(self, image_id: str) -> str | None:
        s = self._state["images"][image_id]
        s["score"] = max(0, s["score"] - 1)
        s["is_new"] = False
        if s["score"] <= 0:
            s["excluded"] = True
        # remove from the current cycle so it isn't shown again this round
        queue = self._state.get("queue", [])
        if image_id in queue:
            queue = [i for i in queue if i != image_id]
        self._state["queue"] = queue
        return self.pick_next()

    def blacklist_image(self, image_id: str) -> None:
        """Set the image score to zero and exclude it without recording a skip."""
        s = self._state["images"][image_id]
        s["score"] = 0
        s["excluded"] = True
        s["is_new"] = False
        s["pending"] = False
        self._state["queue"] = [
            i for i in self._state.get("queue", []) if i != image_id
        ]

    def remove_image(self, image_id: str) -> None:
        """Drop an image and its state entirely (the file itself is being
        deleted) — unlike record_skip's score-to-0 exclusion, this removes the
        id from image_ids/state/queue outright so it can't reappear."""
        self._state.get("images", {}).pop(image_id, None)
        self._state["queue"] = [
            i for i in self._state.get("queue", []) if i != image_id
        ]
        if image_id in self.image_ids:
            self.image_ids.remove(image_id)

    def exclude_from_rotation(self, image_id: str) -> None:
        """Remove an excluded image from active rotation but keep its tombstone.

        Keeping the score-zero state entry prevents a later re-import of the
        same image id from silently receiving a fresh default score.
        """
        entry = self._state.setdefault("images", {}).get(image_id)
        if entry is not None:
            entry["score"] = 0
            entry["excluded"] = True
            entry["is_new"] = False
            entry["pending"] = False
        self._state["queue"] = [
            i for i in self._state.get("queue", []) if i != image_id
        ]
        if image_id in self.image_ids:
            self.image_ids.remove(image_id)

    def record_like(self, image_id: str) -> None:
        """Heart = +1 score (cap 4). No effect once excluded (score 0)."""
        s = self._state["images"][image_id]
        if s["score"] > 0:
            s["score"] = min(self._MAX_SCORE, s["score"] + 1)

    def rename_image(
        self, old_id: str, new_id: str, tags: list[str] | None = None
    ) -> None:
        if old_id == new_id:
            if tags is not None:
                self._state["images"][old_id].setdefault("tags", [])
                self._state["images"][old_id]["tags"] = tags
            return
        imgs = self._state["images"]
        if old_id not in imgs:
            return
        imgs[new_id] = imgs.pop(old_id)
        if tags is not None:
            imgs[new_id]["tags"] = tags
        self.image_ids = [new_id if i == old_id else i for i in self.image_ids]
        # rename inside the queue too, so the pending order survives a rename
        self._state["queue"] = [
            new_id if i == old_id else i for i in self._state.get("queue", [])
        ]

    def set_tags(self, image_id: str, tags: list[str]) -> None:
        """Set feature tags on an image's state entry (no-op if not in state)."""
        if image_id in self._state["images"]:
            self._state["images"][image_id]["tags"] = tags

    def inject_new_batch(self, image_ids: Iterable[str]) -> None:
        """Mark images as the daily new batch + prepend to the front of the queue
        so they show next. Each is shown once (is_new cleared) then drops into
        normal rotation."""
        imgs = self._state.setdefault("images", {})
        queued = []
        for iid in image_ids:
            entry = imgs.setdefault(iid, dict(self._DEFAULTS))
            entry["is_new"] = True
            queued.append(iid)
        queue = self._state.get("queue", [])
        self._state["queue"] = queued + [i for i in queue if i not in set(queued)]

    def reset_weights(self) -> None:
        """Reset active scores and history while preserving excluded entries."""
        for s in self._state["images"].values():
            if not s["excluded"]:
                s["score"] = self._DEFAULT_SCORE
            s["pending"] = False
            s["shown_count"] = 0
            s["last_shown"] = -1
        self._state["seq"] = 0
        self._state["queue"] = []

    def to_state(self) -> dict:
        return self._state
