import sqlite3, unittest, datetime as dt
from usage import report
class Tests(unittest.TestCase):
 def setUp(self):
  self.db=sqlite3.connect(':memory:');self.n=dt.datetime(2026,12,19,0,5).timestamp()
  self.db.executescript('''create table sessions(id,source,parent_session_id,started_at,ended_at,api_call_count,billing_provider,cwd);create table messages(id integer primary key,session_id,role,timestamp);''')
  self.db.executemany('insert into sessions values(?,?,?,?,?,?,?,?)',[('p','local',None,self.n-90000,None,100,'openai-codex','D:/Game'),('s','subagent','p',self.n-600,None,9,'openai-codex',''),('q','local',None,self.n-90,None,1,'other','')]);self.db.executemany('insert into messages(session_id,role,timestamp) values(?,?,?)',[(i,r,self.n-t)for i,r,t in [('p','assistant',400),('s','assistant',20),('p','tool',10),('q','assistant',5)]])
 def test_midnight(self):
  r=report(self.db,self.n,'openai-codex',1);self.assertEqual((r['today'],r['hour'],r['minute'],r['active_children']),(1,2,1,1));self.assertEqual(r['groups'][0]['lifetime'],109);self.assertTrue(r['alert'])
 def test_empty(self):self.assertEqual(report(self.db,self.n,'none',3)['groups'],[])
 def test_all(self):self.assertEqual(report(self.db,self.n,'all',3)['today'],2)
