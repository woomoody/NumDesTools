import math, statistics, time


def limits(counts, floor):
    base = statistics.median(counts) if len(counts) >= 60 else 0
    return max(floor, math.ceil(base*2)), max(math.ceil(floor*1.5), math.ceil(base*3))


class RedGate:
    def __init__(self):
        self.samples = 0
        self.last = None
        self.cooldown = 900

    def notify(self, now, shade):
        self.samples = self.samples + 1 if shade == 2 else 0
        if self.samples != 2:
            return False
        if self.last is not None and now - self.last < self.cooldown:
            return False
        if self.last is None or now - self.last >= 7200:
            self.cooldown = 900
        else:
            self.cooldown = min(3600, self.cooldown * 2)
        self.last = now
        return True


class Watch:
    def __init__(self):
        self.level = self.streak = 0
        self.start = self.history = None

    def tick(self, now, child, rate, warn, lines, burst):
        self.streak = self.streak + 1 if rate >= lines[0] else 0
        causes = []
        if child >= warn:
            causes.append('活跃子代理')
        if self.streak >= 2:
            causes.append('消息密集')
        if burst >= warn*2:
            causes.append('5分钟新建子代理过多')
        if not causes:
            self.start = None
        elif self.start is None:
            self.start = now
        elapsed = now-self.start if self.start is not None else 0
        if elapsed >= 600:
            causes.append(f'持续{int(elapsed//60)}分钟')
        red = child >= warn*2 or (self.streak >= 2 and rate >= lines[1]) or elapsed >= 1800 or burst >= warn*4
        level = 2 if red else int(bool(causes))
        event = ('已恢复','提醒','高负载')[level] if level != self.level else ''
        self.level = level
        return event, '、'.join(causes)

    def read(self, db, report, provider, warn, floor):
        now=time.time()
        r=report(db,now,provider,warn)
        self.minute=r['minute']
        end=int(now//60)*60
        if self.history is None or not 0 <= end-self.history[0] < 3600:
            counts=[x[0] for x in db.execute("""select count(*) from sessions s cross join messages m on m.session_id=s.id
                where m.role='assistant' and m.timestamp>=? and m.timestamp<? and (?='all' or s.billing_provider=?)
                and (s.ended_at is null or s.ended_at>=?)
                group by cast(m.timestamp/60 as integer)""",(end-604800,end,provider,provider,end-604800))]
            self.history=end,counts
        lines=limits(self.history[1],floor)
        self.lines=lines
        event,reason=self.tick(time.monotonic(),r['active_children'],r['minute'],warn,lines,r['spawn5'])
        metric='spawn5' if r['spawn5']>=2*warn else 'active_children' if r['active_children']>=warn else 'minute'
        top=max(r['groups'],key=lambda g:g[metric],default=None)
        source=f"{top['project']} / {top['ref']}" if top and top[metric] else '—'
        text=f"{reason or '观察中'} | 60秒 {r['minute']} (线 {lines[0]}/{lines[1]}) | 活跃子 {r['active_children']} | 5分新子 {r['spawn5']} | {source}"
        return event,text
