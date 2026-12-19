import argparse, datetime as dt, json, os, sqlite3, sys, time, re
from pathlib import Path
from contextlib import closing
from collections import Counter

def report(db, now, provider, warn):
    midnight = dt.datetime.fromtimestamp(now).replace(hour=0,minute=0,second=0,microsecond=0).timestamp()
    start = min(midnight,now-3600)
    sessions = {r[0]:r for r in db.execute('select id,source,parent_session_id,started_at,ended_at,api_call_count,billing_provider,cwd from sessions')}
    groups = {}
    minutes = Counter()
    trend = [0]*12
    for sid,kind,parent,born,end,calls,prov,cwd in sessions.values():
        if provider!='all' and prov!=provider:
            continue
        root=sid
        seen=set()
        while root in sessions and sessions[root][1]=='subagent' and root not in seen:
            seen.add(root)
            root=sessions[root][2] or root
        main=sessions.get(root,sessions[sid])
        project=re.sub(r'[^\w. -]','_',Path((main[7] or '').replace('\\','/')).name)[:24] or '-'
        g=groups.setdefault(root,dict(project=project,ref=root[-8:],today=0,hour=0,minute=0,children=0,active_children=0,active=0,lifetime=0,tools=0))
        g.setdefault('spawn5',0)
        if kind=='subagent' and now-300 < born <= now:
            g['spawn5']+=1
        g['lifetime']+=calls or 0
        if end and end<start and born<start:
            continue
        if kind=='subagent' and midnight<=born<=now:
            g['children']+=1
        recent=False
        for role,ts in db.execute('select role,timestamp from messages where session_id=? and timestamp between ? and ? and role in (\'assistant\',\'tool\')',(sid,start,now)):
            recent |= ts>now-300
            if role=='tool':
                g['tools']+=ts>=midnight
                continue
            g['today']+=ts>=midnight
            g['hour']+=ts>now-3600
            g['minute']+=ts>now-60
            if ts>now-3600:
                minutes[int(ts//60)]+=1
                trend[11-int((now-ts)//300)]+=1
        if not end and (recent or born>now-300):
            g['active']+=1
            g['active_children']+=kind=='subagent'
    rows=sorted((g for g in groups.values() if any(g[k] for k in ('today','hour','children','active','tools'))),key=lambda g:(g['hour'],g['today']),reverse=True)
    r={k:sum(g[k] for g in rows) for k in ('today','hour','minute','children','active','active_children','tools')}
    r.update(groups=rows,alert=r['active_children']>=warn,peak=max(minutes.values(),default=0),trend=trend,provider=provider,at=dt.datetime.fromtimestamp(now).strftime('%Y-%m-%d %H:%M:%S'))
    r['spawn5']=sum(g['spawn5'] for g in groups.values())
    return r

def draw(r):
    print('LazyUsage  |  '+r['at']+'  |  '+r['provider']+'  |  只读')
    print('助手消息  今日 {today}   近1小时 {hour}   近60秒 {minute}   近1小时自然分钟峰值 {peak}'.format(**r))
    print('今日工具记录 {tools}   今日新子会话 {children}   近期活跃 {active}（含子会话 {active_children}）'.format(**r))
    print('每5分钟消息数 · 旧 → 新  ',' '.join(map(str,r['trend'])))
    if r['alert']: print('【提醒】近期活跃子会话达到本地观察线，不会自动中止任务。')
    print('\n父会话尾号    60秒   小时   今日   新子   活跃子   整组累计调用   工作目录')
    for g in r['groups'][:12]:
        print('{ref:8} {minute:8} {hour:6} {today:6} {children:6} {active_children:8} {lifetime:14}   {project}'.format(**g))
    print('\n活跃估计：未结束且5分钟内新建或有助手/工具记录。累计调用是 Hermes 计数，不是 HTTP RPM。')

def main():
    p=argparse.ArgumentParser(description='本地 Hermes 负载观察，默认看 openai-codex')
    p.add_argument('--provider',default='openai-codex',help='all 或 provider 名')
    p.add_argument('--warn',type=int,default=4,help='活跃子会话提醒线')
    p.add_argument('--watch',type=int,default=0,help='刷新间隔秒数，至少 10 秒；Ctrl+C 退出')
    p.add_argument('--json',action='store_true');p.add_argument('--dump',action='store_true')
    p.add_argument('--tui',action='store_true',help='交互面板；可组合 --dump 检查静态画面')
    p.add_argument('--keys',help='无头验收用，如 down,enter')
    p.add_argument('--tray',action='store_true',help='独立托盘监控；配合 --dump 单次检查')
    args=p.parse_args()
    if args.warn<1 or (args.watch and args.watch<10):p.error('提醒线至少 1；轮询至少 10 秒')
    path=Path(os.environ.get('HERMES_HOME') or Path.home()/'AppData/Local/hermes')/'state.db'
    if args.tray:
        sys.path.insert(0,str(Path(__file__).resolve().parent))
        from tray import start
        return start(path,args,report)
    if not args.json and (args.tui or (not args.dump and not args.watch and sys.stdin.isatty() and sys.stdout.isatty())):
        sys.path.insert(0,str(Path(__file__).resolve().parent))
        from panel import run
        return run(path,args,report)
    while True:
        with closing(sqlite3.connect(path.resolve().as_uri()+'?mode=ro',uri=True,timeout=1)) as db:
            db.execute('pragma query_only=on');db.execute('begin');r=report(db,time.time(),args.provider,args.warn)
        if args.json:print(json.dumps(r,ensure_ascii=False),flush=True)
        else:draw(r)
        if not args.watch or args.dump:break
        time.sleep(args.watch)
if __name__=='__main__':
    try:main()
    except KeyboardInterrupt:pass
    except sqlite3.Error as e:sys.exit('Hermes 统计库不可用：'+str(e))
