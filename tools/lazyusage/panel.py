import datetime, time, sqlite3, re, msvcrt
from contextlib import closing
from rich.console import Console, Group
from rich.table import Table
from rich.text import Text
from rich.panel import Panel as Box
from rich.live import Live

SORT={'hour':'近1小时','today':'今日','active_children':'活跃子代理','lifetime':'累计调用'}
class Panel:
    def __init__(self,warn,interval):
        self.warn,self.interval=warn,interval
        self.page,self.sort,self.index='main','hour',0
        self.selected=None

    def key(self,k):
        if k=='q':return False
        if k=='esc':self.page='main'
        elif k=='s':self.page='settings'
        elif k=='h':self.page='history'
        elif k=='c':self.page='clients'
        elif self.page=='settings':
            if k in ('+','-'):self.warn=max(1,self.warn+(1 if k=='+' else -1))
            if k in ('left','right'):self.interval=max(10,self.interval+(10 if k=='right' else -10))
        elif self.page=='main':
            if k=='tab':
                keys=list(SORT);self.sort=keys[(keys.index(self.sort)+1)%len(keys)];self.index=0;self.selected=None
            if k in ('up','down'):
                self.index=max(0,self.index+(1 if k=='down' else -1));self.selected=None
            if k=='enter':self.page='detail'
        return True

    def view(self,r,titles,days,height):
        items=sorted(r['groups'],key=lambda g:-g[self.sort]);self.index=next((i for i,g in enumerate(items) if g['ref']==self.selected),min(self.index,max(0,len(items)-1)))
        g=items[self.index] if items else None
        if g:self.selected=g['ref']
        def label(x):return titles.get(x['ref']) or x['project']
        notice=r.get('notice','')
        high=bool(notice and notice!='已恢复')
        header=Text(f" LazyUsage  /  {r['provider']}    {r['at']}    {self.interval}s   "+(notice or '只读观察'),style='bold yellow' if high else 'bold cyan')
        if high and items:
            metric='active_children' if '子代理' in notice else 'minute'
            top=max(items,key=lambda x:x[metric])
            header.append(f"\n 主要来源 {label(top)} / {top['ref']}  活跃子 {top['active_children']}  60秒消息 {top['minute']}")
        trend=''.join('▁▂▃▄▅▆▇█'[round(7*v/max(1,max(r['trend'])))] for v in r['trend'])
        kpi=Text(f" 今日消息 {r['today']:,}   近1小时 {r['hour']}   60秒 {r['minute']}   活跃 {r['active']}   其中子代理 {r['active_children']}\n {trend}  每格5分钟   分钟峰值 {r['peak']}   今日新子会话 {r['children']}   工具记录 {r['tools']}",style='bright_white')
        if self.page=='main':
            body=Table('会话 / '+SORT[self.sort],'尾号','60秒','1小时','今日','新子','活跃子','累计调用',expand=True,box=None,padding=(0,1),header_style='cyan',show_edge=False)
            size=max(1,height-12);start=self.index//size*size
            for x in items[start:start+size]:
                body.add_row(Text(label(x),no_wrap=True,overflow='ellipsis'),x['ref'],*[str(x[k]) for k in ('minute','hour','today','children','active_children','lifetime')],style='bold black on cyan' if x is g else '')
            if not items:body=Text('当前范围无记录')
        elif self.page=='clients':
            from clients import snapshot
            rows=snapshot()
            body=Table('来源','创建账号','线程','5分更新','最后更新','最新尾号',box=None,expand=True)
            for x in rows or []:
                stamp=time.strftime('%Y-%m-%d %H:%M',time.localtime(x['last']))
                body.add_row(x['client'],x['account'],str(x['threads']),str(x['recent']),stamp,Text(x['ref']))
            note='库不可用' if rows is None else ('无记录' if not rows else '全库；匿名编号仅本次有效')
            body=Group(Text('上方仅 Hermes，账号未知。下方 Codex '+note),body,
                       Text('创建账号不代表当前登录。线程更新不计入预警。官方额度请看 Codex /status。'))
        elif self.page=='history':
            body=Table('本地日期','新会话','其中子代理','这批会话累计调用',box=None,expand=True)
            for row in days:body.add_row(*map(str,row))
            body=Group(body,Text('按创建日期分组，跨日调用归入创建日，不是每日实际请求量。',style='yellow'))
        elif self.page=='settings':body=Text(f'本次观察设置（退出还原）\n\n + / -   活跃子代理提醒线：{self.warn}\n ← / →   刷新间隔：{self.interval} 秒\n\n仅提示，不限流，不停止任务。')
        elif g:body=Text(f"{label(g)}   /   {g['ref']}   /   {g['project']}\n\n今日助手消息 {g['today']}   工具记录 {g['tools']}   新子会话 {g['children']}\n近1小时 {g['hour']}   近60秒 {g['minute']}   活跃子会话 {g['active_children']}\n父子会话累计调用 {g['lifetime']:,}（含历史，不是今日量）")
        else:body=Text('无会话')
        return Group(header,kpi,Box(body,border_style='cyan',title={'main':'Hermes 会话排行 · 账号未知','clients':'本机 Codex 来源','history':'近七日新建会话','settings':'设置','detail':'会话详情'}[self.page]),Text(' ↑↓ 选择   Enter 详情   Tab 排序   C 客户端   H 历史   S 设置   Esc 返回   Q 退出',style='bold green'),Text(' 面板静音，托盘连续两次红色才通知。助手消息不是 HTTP RPM。',style='dim'))

def run(path,args,report):
    from alarm import Alarm
    alarm=Alarm()
    ui=Panel(args.warn,args.watch or 30);console=Console();deadline=0
    def frame():
        nonlocal deadline
        now=time.time()
        with closing(sqlite3.connect(path.resolve().as_uri()+'?mode=ro',uri=True,timeout=1)) as db:
            db.execute('pragma query_only=on');db.execute('begin');r=report(db,now,args.provider,ui.warn)
            titles={k:re.sub(r'[^\w .()·/-]','',v or '')[:32] for k,v in db.execute("select substr(id,-8),substr(title,1,48) from sessions where source!='subagent'")}
            start=(datetime.date.today()-datetime.timedelta(days=6)).isoformat()
            days=db.execute("select date(started_at,'unixepoch','localtime') d,count(*),sum(source='subagent'),sum(coalesce(api_call_count,0)) from sessions where date(started_at,'unixepoch','localtime')>=? and (?='all' or billing_provider=?) group by 1 order by 1 desc",(start,args.provider,args.provider)).fetchall()
        event=alarm.sample(r['active_children'],r['minute'],ui.warn)
        r['notice']=alarm.reason or event

        deadline=time.monotonic()+ui.interval
        return r,titles,days
    data=frame()
    if args.dump or not console.is_terminal:
        for key in (args.keys or '').split(','):ui.key(key)
        console.print(ui.view(*data,console.height));return
    with Live(ui.view(*data,console.height),console=console,screen=True,auto_refresh=False) as live:
        while True:
            if msvcrt.kbhit():
                k=msvcrt.getwch().lower()
                if k in ('\xe0','\x00'):k={'H':'up','P':'down','K':'left','M':'right'}.get(msvcrt.getwch(),'')
                old=ui.interval
                if not ui.key({'\r':'enter','\t':'tab','\x1b':'esc'}.get(k,k)):break
                if old!=ui.interval:deadline=time.monotonic()+ui.interval
            elif time.monotonic()>=deadline:data=frame()
            else:time.sleep(.12);continue
            live.update(ui.view(*data,console.height),refresh=True)
