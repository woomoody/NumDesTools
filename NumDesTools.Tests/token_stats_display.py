"""Derived model-family totals for display/export; canonical raw costs stay intact."""
from collections import Counter
import re


METRICS = ("input", "output", "cache_read", "cache_write", "cost")
MODEL_NAME_LIMIT = 36
_GPT = re.compile(r"gpt-\d+(?:\.\d+)*-([a-z][a-z0-9]*)(?:-900k)?\Z", re.IGNORECASE)
_CLAUDE = re.compile(r"claude-(opus|sonnet|haiku)-\d+(?:-\d+)*\Z", re.IGNORECASE)
_GLM = re.compile(r"glm-\d+(?:\.\d+)*-(flash|air)(?:-(?:completion|message|claude))?\Z", re.IGNORECASE)
_DEEPSEEK = re.compile(r"(?:deepseek/)?deepseek-v\d+(?:\.\d+)*-(flash|pro)(?:-(?:free|\d{4,8}))?\Z", re.IGNORECASE)
_HY = re.compile(r"(?:tencent/)?hy(\d+)(?:-(?:preview|free)(?:-\d{8})?)?\Z", re.IGNORECASE)
_GEMINI = re.compile(r"gemini-\d+(?:\.\d+)*-(pro|flash)(?:-(?:preview|latest))?(?:-customtools)?\Z", re.IGNORECASE)


def model_group_key(model):
    """Return a conservative family candidate, retaining distinct product tiers."""
    for pattern, fmt in ((_GPT, "gpt-xx-{}"), (_CLAUDE, "claude-{}-xx"),
                         (_GLM, "glm-xx-{}"), (_DEEPSEEK, "deepseek-vxx-{}"),
                         (_HY, "hy{}-family"), (_GEMINI, "gemini-xx-{}")):
        match = pattern.fullmatch(model)
        if match:
            return fmt.format(match.group(1).lower())
    return model


def model_group_mapping(model_names):
    """Only group a family when at least two different raw names actually occur."""
    candidates = {name: model_group_key(name) for name in model_names}
    sizes = Counter(group for name, group in candidates.items() if group != name)
    return {name: group for name, group in candidates.items()
            if group != name and sizes[group] >= 2}


def group_model_usage(models, mapping=None):
    """Sum already-priced counters/costs, never applying a shared family price."""
    mapping = model_group_mapping(models) if mapping is None else mapping
    groups = {}
    for model, usage in models.items():
        # A raw model literally named "gpt-xx-sol" must not collide with its family.
        family = mapping.get(model)
        key = (family is not None, family if family is not None else model)
        if key not in groups:
            groups[key] = {"members": [], **{metric: 0 for metric in METRICS}}
        group = groups[key]
        group["members"].append(model)
        for metric in METRICS:
            group[metric] += usage[metric]
    for group in groups.values():
        group["members"].sort()
    return groups


def display_model_name(key, members):
    is_group, name = key
    return f"{name}（包含：{'、'.join(members)}）" if is_group else name


def grouped_model_daily(model_daily, mapping):
    """Serializable grouped daily metrics; model_daily itself remains raw."""
    return {day: [{"name": key[1], **usage}
                  for key, usage in group_model_usage(models, mapping).items()]
            for day, models in model_daily.items()}
