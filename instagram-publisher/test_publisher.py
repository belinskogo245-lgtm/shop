import datetime as dt
import unittest
from publisher import *

class State:
    def __init__(self): self.data={"records":{}}; self.history=[]
    def save(self): self.history.append(json.loads(json.dumps(self.data)))
    def media(self,item): return "https://example.org/card.jpg"

class API:
    def __init__(self): self.calls=[]; self.current="FINISHED"; self.uncertain=False
    def create(self,kind,item): self.calls.append("create"); return "123"
    def status(self,c): return self.current
    def publish(self,c):
        self.calls.append("publish")
        if self.uncertain: raise Stop("timeout")
        self.current="PUBLISHED"; return "124"

class PublisherTests(unittest.TestCase):
    def setUp(self):
        self.now=dt.datetime(2026,12,26,9,20,tzinfo=dt.timezone.utc); self.slot=story_slot(self.now)
        self.s=State(); self.a=API(); self.item={"key":"story:42","sku":"42"}
    def test_slot(self):
        self.assertEqual(self.slot,"2026-12-26T16"); self.assertTrue(due(self.now,"reel"))
        self.assertEqual(reel_slot(self.now+dt.timedelta(hours=3)),"2026-12-26T16")
        self.assertEqual(reel_slot(self.now+dt.timedelta(hours=4)),"2026-12-26T20")
        self.assertEqual(story_slot(self.now+dt.timedelta(hours=1)),"2026-12-26T17")
        self.assertEqual(story_slot(self.now+dt.timedelta(hours=2)),"2026-12-26T18")
        self.assertFalse(due(self.now+dt.timedelta(hours=1,minutes=-20),"story"))
        self.assertFalse(due(self.now+dt.timedelta(minutes=-20),"story"))
        self.assertFalse(due(self.now+dt.timedelta(minutes=-20),"reel"))
    def test_stock_and_dedupe(self):
        rows=[[1,"cat","x","10",2,True,"https://example.org/a.jpg"],[1,"cat","x","10",2,True,"https://example.org/a.jpg"],[2,"cat","y","10",2,"нет","https://example.org/b.jpg"],[3,"Оригинальный парфюм AD","z","10",2,True,"https://example.org/c.jpg"],[4,"cat","z","10",2,True,"https://example.org/c.jpg"]]
        self.assertEqual([x["sku"] for x in catalog_rows(rows,{"4"})],["1"])
    def test_budget(self):
        self.assertEqual(story_budget(39,9,0),1)
        self.assertEqual(story_budget(40,9,0),0)
        self.assertEqual(story_budget(0,2,0),0)
        self.assertEqual(story_budget(0,3,0),1)
        self.assertEqual(story_budget(0,9,1),0)
        self.assertEqual(story_budget(0,9,3),0)
    def test_publish_checkpoints_and_no_repeat(self):
        self.assertTrue(execute(self.a,self.s,"story",self.item,self.slot,self.now))
        self.assertEqual([x["records"]["story:42"]["phase"] for x in self.s.history],["reserved","container","publishing","confirmed"])
        self.assertFalse(execute(self.a,self.s,"story",self.item,self.slot,self.now))
        self.assertEqual(self.a.calls,["create","publish"])
    def test_unknown_outcome_is_not_retried(self):
        self.a.uncertain=True
        with self.assertRaises(Stop):execute(self.a,self.s,"story",self.item,self.slot,self.now)
        with self.assertRaises(Stop):execute(self.a,self.s,"story",self.item,self.slot,self.now)
        self.assertEqual(self.a.calls,["create","publish"])
        self.a.current="PUBLISHED"
        self.assertTrue(execute(self.a,self.s,"story",self.item,self.slot,self.now))
        self.assertEqual(self.a.calls,["create","publish"])
    def test_processing_resumes(self):
        self.a.current="IN_PROGRESS"
        with self.assertRaises(Stop):execute(self.a,self.s,"story",self.item,self.slot,self.now)
        self.a.current="FINISHED"
        self.assertTrue(execute(self.a,self.s,"story",self.item,self.slot,self.now))
        self.assertEqual(self.a.calls,["create","publish"])
    def test_expired_replaced_only_before_publish(self):
        self.a.current="EXPIRED"
        with self.assertRaises(Stop):execute(self.a,self.s,"story",self.item,self.slot,self.now)
        self.a.current="FINISHED"
        self.assertTrue(execute(self.a,self.s,"story",self.item,self.slot,self.now))
        self.assertEqual(self.a.calls,["create","create","publish"])
if __name__=="__main__": unittest.main()
