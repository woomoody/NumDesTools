import os, sqlite3
from contextlib import closing
from pathlib import Path


def summary(db, now):
    rows = db.execute("""
        WITH t AS (SELECT CASE WHEN source IN ('cli','vscode','exec') THEN source ELSE '其他' END client,
          nullif(trim(creator_account_id),'') owner, updated_at, substr(id,-8) ref FROM threads),
        ranked AS (SELECT *, dense_rank() OVER (ORDER BY owner DESC) n FROM t)
        SELECT client, CASE WHEN owner IS NULL THEN '未知' ELSE '匿名' || n END,
               count(*),sum(updated_at > ? AND updated_at <= ?),max(updated_at),ref
        FROM ranked GROUP BY client,n ORDER BY max(updated_at) DESC
    """, (now-300, now))
    return [dict(zip(('client','account','threads','recent','last','ref'),row)) for row in rows]


def snapshot():
    import time
    home = Path(os.getenv('CODEX_HOME') or Path.home()/'.codex')
    try:
        path = (home/'state_5.sqlite').resolve()
        with closing(sqlite3.connect(path.as_uri()+'?mode=ro', uri=True, timeout=.3)) as db:
            db.execute('pragma query_only=on')
            return summary(db, time.time())
    except (OSError, sqlite3.Error):
        return None
