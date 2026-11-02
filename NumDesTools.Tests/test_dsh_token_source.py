import json
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import zstandard as zstd

from dsh_token_source import collect_dsh_usage


class DshTokenSourceTests(unittest.TestCase):
    def _write_session(self, root, workspace, session_id, events, journal_name='session.jsonl.zstd'):
        session_dir = Path(root) / workspace / session_id
        session_dir.mkdir(parents=True, exist_ok=True)
        payload = ''.join(json.dumps(event) + '\n' for event in events).encode('utf-8')
        compressed = zstd.ZstdCompressor().compress(payload)
        (session_dir / journal_name).write_bytes(compressed)

    def test_collects_gpt_usage_from_all_workspaces_without_message_content(self):
        with tempfile.TemporaryDirectory() as root:
            stamp = datetime(2026, 11, 2, 12, 0, 0).timestamp()
            self._write_session(root, '--C-Users-cent-CCDS--', 'gpt-session', [
                {
                    'type': 'request/header',
                    'data': {'header': {'config': {'model': 'gpt-5.3-codex'}}},
                },
                {
                    'type': 'assistant/chunk',
                    'time': stamp,
                    'data': {
                        'chunk': {
                            'usage': {
                                'inputTokens': 1200,
                                'outputTokens': 340,
                                'cacheReadTokens': 80,
                                'cacheWriteTokens': 20,
                            },
                            'message': 'must not be returned',
                        },
                    },
                },
            ])
            self._write_session(root, '--C-Users-cent-CCGame--', 'legacy-session', [
                {
                    'type': 'request/header',
                    'data': {'header': {'config': {'model': 'deepseek-v4-flash'}}},
                },
                {
                    'type': 'assistant/chunk',
                    'time': int(stamp * 1000),
                    'data': {'chunk': {'usage': {'inputTokens': 10, 'outputTokens': 2}}},
                },
                {
                    'type': 'assistant/chunk',
                    'time': stamp - 86400,
                    'data': {'chunk': {'usage': {'inputTokens': 999, 'outputTokens': 999}}},
                },
            ])
            v4_usage = {
                'inputTokens': 30,
                'outputTokens': 7,
                'cacheReadTokens': 12,
                'cacheWriteTokens': 2,
                'totalTokens': 49,
            }
            self._write_session(root, '--C-Users-cent-CCDS--', 'v4-session', [
                {
                    'type': 'request/header',
                    'data': {'header': {'config': {'model': 'gpt-6-luna'}}},
                },
                {
                    'type': 'assistant/message',
                    'time': int(stamp * 1000),
                    'data': {
                        'usage': v4_usage,
                        'stream': [{'chunk': {'usage': v4_usage}}],
                    },
                },
            ], journal_name='session.v4.jsonl.zstd')

            records = collect_dsh_usage('2026-11-01', sessions_root=root)

        self.assertEqual(len(records), 3)
        by_model = {record[1]: record for record in records}
        gpt = by_model['gpt-5.3-codex']
        self.assertEqual(gpt[2:6], (1200, 340, 80, 20))
        self.assertIn('--C-Users-cent-CCDS--', gpt[6])
        self.assertEqual(by_model['deepseek-v4-flash'][2:6], (10, 2, 0, 0))
        self.assertIn('CCGame', by_model['deepseek-v4-flash'][6])
        gpt_v4 = by_model['gpt-6-luna']
        self.assertEqual(gpt_v4[2:6], (30, 7, 12, 2))
        self.assertTrue(all(len(record) == 7 for record in records))

    def test_skips_usage_on_or_before_frozen_date(self):
        with tempfile.TemporaryDirectory() as root:
            stamp = datetime(2026, 11, 1, 12, 0, 0).timestamp()
            self._write_session(root, '--workspace--', 'old-session', [{
                'type': 'assistant/chunk',
                'time': stamp,
                'data': {'chunk': {'usage': {'inputTokens': 100, 'outputTokens': 50}}},
            }])

            records = collect_dsh_usage('2026-11-01', sessions_root=root)

        self.assertEqual(records, [])


if __name__ == '__main__':
    unittest.main()
