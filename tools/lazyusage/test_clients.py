import unittest, sqlite3
from clients import summary

class ClientTests(unittest.TestCase):
    def test_account_and_source(self):
        with sqlite3.connect(':memory:') as db:
            db.executescript("""create table threads(source,creator_account_id,updated_at,id);
            insert into threads values ('cli','private',999,'abc'),('vscode',null,10,'def'),('other','private',900,'ghi');""")
            rows=summary(db,1000)
            self.assertNotIn('private',str(rows))
            self.assertEqual(sum(x['recent'] for x in rows),2)
            self.assertEqual(len(set(x['account'] for x in rows)),2)
            self.assertIn('未知',str(rows))
