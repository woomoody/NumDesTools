"""Read token-usage metadata from DSH session journals."""
from __future__ import annotations

import io
import json
import os
from datetime import datetime, timezone
from typing import Callable, List, Optional, Tuple

UsageRecord = Tuple[str, str, int, int, int, int, str]


def collect_dsh_usage(
    frozen_date: str,
    sessions_root: Optional[str] = None,
    warning_printer: Callable[[str], None] = print,
) -> List[UsageRecord]:
    """Collect model/token counters from every workspace under ``~/.dsh/sessions``.

    Only model, timestamp, and usage counters are returned; message content is
    never included in the output records.
    """
    root = sessions_root or os.path.expanduser('~/.dsh/sessions')
    if not os.path.isdir(root):
        return []

    try:
        import zstandard as zstd
    except Exception as exc:
        warning_printer(f'  [warn] dsh zstandard unavailable: {exc}')
        return []

    try:
        mtime_cut = datetime.fromisoformat(frozen_date).replace(tzinfo=timezone.utc).timestamp() - 2 * 86400
    except (TypeError, ValueError, OverflowError):
        mtime_cut = 0

    records: List[UsageRecord] = []
    for workspace_key in sorted(os.listdir(root)):
        workspace_path = os.path.join(root, workspace_key)
        if not os.path.isdir(workspace_path):
            continue

        # Keep the old CCGame project key stable so existing history remains
        # grouped identically; other workspace keys are kept as DSH encodes them.
        workspace_label = (
            os.path.expanduser('~/CCGame')
            if workspace_key == '--C-Users-cent-CCGame--'
            else workspace_key
        )

        for dirpath, _, filenames in os.walk(workspace_path):
            # v4 is canonical if both journal formats happen to exist for one session.
            if 'session.v4.jsonl.zstd' in filenames:
                journal_name = 'session.v4.jsonl.zstd'
                is_v4 = True
            elif 'session.jsonl.zstd' in filenames:
                journal_name = 'session.jsonl.zstd'
                is_v4 = False
            else:
                continue

            path = os.path.join(dirpath, journal_name)
            relative_session = os.path.relpath(dirpath, workspace_path).replace(os.sep, '/')
            project_key = f'[dsh]{workspace_label}/{relative_session}'
            try:
                if os.path.getmtime(path) < mtime_cut:
                    continue
                model = 'deepseek-v4-flash'
                with open(path, 'rb') as compressed:
                    reader = zstd.ZstdDecompressor().stream_reader(compressed)
                    with io.TextIOWrapper(reader, encoding='utf-8', errors='replace') as lines:
                        for line in lines:
                            try:
                                obj = json.loads(line)
                            except Exception:
                                continue
                            if not isinstance(obj, dict):
                                continue

                            event_data = obj.get('data') if isinstance(obj.get('data'), dict) else {}
                            if obj.get('type') == 'request/header':
                                header = event_data.get('header') if isinstance(event_data.get('header'), dict) else {}
                                config = header.get('config') if isinstance(header.get('config'), dict) else {}
                                model = config.get('model') or model

                            if is_v4:
                                # v4 stores canonical per-message usage in data.usage.
                                # The same counters are repeated on the last stream chunk;
                                # do not sum stream usage as well.
                                usage = event_data.get('usage') if obj.get('type') == 'assistant/message' else None
                                model = event_data.get('model') or model
                            else:
                                chunk = event_data.get('chunk') if isinstance(event_data.get('chunk'), dict) else {}
                                usage = chunk.get('usage') if obj.get('type') == 'assistant/chunk' else None

                            if not isinstance(usage, dict):
                                continue

                            input_tokens = usage.get('inputTokens') or 0
                            output_tokens = usage.get('outputTokens') or 0
                            cache_read_tokens = usage.get('cacheReadTokens') or 0
                            cache_write_tokens = usage.get('cacheWriteTokens') or 0
                            if input_tokens + output_tokens + cache_read_tokens + cache_write_tokens == 0:
                                continue

                            timestamp = obj.get('time')
                            if isinstance(timestamp, (int, float)) and timestamp > 1_000_000_000_000:
                                timestamp /= 1000
                            if not isinstance(timestamp, (int, float)):
                                continue
                            date_str = datetime.fromtimestamp(timestamp).strftime('%Y-%m-%d')
                            if date_str <= frozen_date:
                                continue

                            records.append((
                                date_str,
                                model,
                                input_tokens,
                                output_tokens,
                                cache_read_tokens,
                                cache_write_tokens,
                                project_key,
                            ))
            except Exception as exc:
                warning_printer(f'  [warn] dsh {path}: {exc}')

    return records
