import os, sqlite3, subprocess, sys, time
from contextlib import closing
from pathlib import Path
import win32api as api, win32con as c, win32event, win32gui as gui
from monitor import Watch, RedGate
import badge


def start(path,args,report):
    if not args.dump and Path(sys.executable).name.lower()!='pythonw.exe':
        subprocess.Popen([str(Path(sys.executable).with_name('pythonw.exe')), '-I','-B','-X','utf8',*sys.argv],creationflags=subprocess.CREATE_NO_WINDOW)
        return
    tray(path,args,report)


def tray(path,args,report,smoke=False):
    watch=Watch()
    floor=20
    interval=args.watch or 30
    def sample():
        with closing(sqlite3.connect(path.resolve().as_uri()+'?mode=ro',uri=True,timeout=1)) as db:
            db.execute('pragma query_only=on')
            db.execute('begin')
            return watch.read(db,report,args.provider,args.warn,floor)
    if args.dump:
        print(args.provider,*sample())
        return
    name='NumDesLazyUsage'+('Test' if smoke else '')
    guard=win32event.CreateMutex(None,False,'Local\\'+name)
    if api.GetLastError()==183:
        return 'duplicate'
    callback=c.WM_USER+32
    restart=gui.RegisterWindowMessage('TaskbarCreated')
    running=True
    added=False
    due=0
    def open_panel():
        subprocess.Popen([str(Path(sys.executable).with_name('python.exe')),'-I','-B','-X','utf8',str(Path(__file__).with_name('usage.py')),'--tui','--provider',args.provider,'--warn',str(args.warn),'--watch',str(interval)],creationflags=subprocess.CREATE_NEW_CONSOLE)
    def proc(hwnd,msg,w,l):
        nonlocal running,added,due,interval,floor
        if msg==restart:
            added=False
            due=0
        elif msg==c.WM_CLOSE:
            running=False
        elif msg==callback and l==c.WM_LBUTTONDBLCLK:
            open_panel()
        elif msg==callback and l==c.WM_RBUTTONUP:
            menu=gui.CreatePopupMenu()
            choices=[('活跃子代理',args.warn,(2,4,8)),('消息下限/分钟',floor,(10,20,30)),('刷新秒数',interval,(10,30,60))]
            try:
                gui.AppendMenu(menu,0,1,'打开详情')
                for i,(label,current,values) in enumerate(choices,1):
                    gui.AppendMenu(menu,c.MF_SEPARATOR,0,None)
                    for j,v in enumerate(values):
                        gui.AppendMenu(menu,c.MF_CHECKED if current==v else 0,10*i+j,f'{label}：{v}')
                gui.AppendMenu(menu,0,2,'退出监控')
                gui.SetForegroundWindow(hwnd)
                cmd=gui.TrackPopupMenu(menu,c.TPM_RETURNCMD|c.TPM_RIGHTBUTTON,*gui.GetCursorPos(),0,hwnd,None)
                gui.PostMessage(hwnd,c.WM_NULL,0,0)
                if cmd==1: open_panel()
                elif cmd==2: running=False
                elif cmd>=10:
                    i,j=divmod(cmd,10)
                    v=choices[i-1][2][j]
                    if i==1: args.warn=v
                    elif i==2: floor=v
                    else:
                        interval=v
                        due=min(due,time.monotonic()+v)
            finally:
                gui.DestroyMenu(menu)
        else:
            return gui.DefWindowProc(hwnd,msg,w,l)
        return 0
    wc=gui.WNDCLASS()
    wc.hInstance=api.GetModuleHandle(None)
    wc.lpszClassName=name
    wc.lpfnWndProc=proc
    atom=gui.RegisterClass(wc)
    hwnd=gui.CreateWindow(atom,name,0,0,0,0,0,0,0,wc.hInstance,None)
    failed=False
    gate=RedGate()
    try:
        while running:
            if gui.PumpWaitingMessages() or not running: break
            if time.monotonic()>=due:
                try:
                    event,text=sample()
                    if failed and not event: event='数据恢复'
                    failed=False
                    level=watch.level
                except sqlite3.Error:
                    event='' if failed else '读取失败'
                    failed=True
                    watch=Watch()
                    text='Hermes 数据库不可用，稍后重试'
                    level=2
                shade=0 if failed else badge.shade(watch.minute,watch.lines)
                icon=badge.icon(None if failed else watch.minute,shade)
                event='消息持续高负载' if gate.notify(time.monotonic(),shade) else ''
                flags=gui.NIF_ICON|gui.NIF_MESSAGE|gui.NIF_TIP
                if event and not smoke: flags|=gui.NIF_INFO
                data=(hwnd,19451,flags,callback,icon,('LazyUsage '+text)[:126],text,8000,'LazyUsage '+event,gui.NIIF_WARNING if level else gui.NIIF_INFO)
                try:
                    gui.Shell_NotifyIcon(gui.NIM_MODIFY if added else gui.NIM_ADD,data)
                    added=True
                except gui.error:
                    if smoke: raise
                    added=False
                finally:
                    gui.DestroyIcon(icon)
                due=time.monotonic()+interval
                if smoke:
                    assert tray(path,args,report,True)=='duplicate'
                    gui.PostMessage(hwnd,c.WM_CLOSE,0,0)
            time.sleep(.25)
    finally:
        if added: gui.Shell_NotifyIcon(gui.NIM_DELETE,(hwnd,19451))
        gui.DestroyWindow(hwnd)
        gui.UnregisterClass(name,wc.hInstance)
        guard.Close()
    return 'closed'
