"""Isolated Instagram publisher. No credentials in source, no writes to MiniApp."""
import argparse, datetime as dt, hashlib, io, json, os, pathlib, re, subprocess, sys, time
import urllib.parse as up
import urllib.request as ur
import urllib.error as ue
from zoneinfo import ZoneInfo

TZ = ZoneInfo("Asia/Krasnoyarsk")
ACCOUNT = "aromaopt.pro"
SHOP = "https://belinskogo245-lgtm.github.io/shop/"
BRANCH = "instagram-publisher-state"
ROOT = pathlib.Path(__file__).resolve().parent
SEED = "5297 5299 5300 5301 5302 5303 5304 5305 5306 5307 253894 2132 2133 2134 2135 1719 1 2 3 1720 1721 1722 4 5".split()

class Stop(Exception): pass
def stamp(now): return now.astimezone(dt.timezone.utc).isoformat()
def parse(value): return dt.datetime.fromisoformat(value.replace("Z","+00:00"))
def story_slot(now):
    local = now.astimezone(TZ)
    return local.replace(hour=local.hour//2*2).strftime("%Y-%m-%dT%H")
def reel_slot(now):
    local = now.astimezone(TZ)
    return local.replace(hour=local.hour//4*4).strftime("%Y-%m-%dT%H")
def due(now, kind):
    local = now.astimezone(TZ)
    period = 2 if kind=="story" else 4
    return local.minute >= (15 if kind=="story" else 20) or local.hour%period!=0
def story_budget(active, remaining, already): return max(0,min(3-already,40-active,remaining))
def stock(v): return str(v or "").strip().lower() not in ("","нет","0","false","no","-","нет в наличии")
def catalog_rows(rows, retired=()):
    seen=set()
    for r in rows:
        if not isinstance(r,list) or len(r)<7: continue
        sku=str(r[0])
        if sku in seen or sku in retired or not stock(r[5]) or not r[2] or r[1]=="Оригинальный парфюм AD": continue
        try: price=float(r[4])
        except (ValueError,TypeError): continue
        if price<=0: continue
        photos=[u for u in re.split(r"[,\s]+",str(r[6])) if u.startswith("https://")]
        if not photos: continue
        seen.add(sku)
        yield dict(key="story:"+sku,sku=sku,name=str(r[2]),volume=str(r[3] or ""),price=price,url=photos[0])
def get(url, limit=20_000_000):
    if up.urlparse(url).scheme!="https": raise Stop("HTTPS required")
    try:
        with ur.urlopen(ur.Request(url,headers={"User-Agent":"Aromaopt-Publisher/1"}),timeout=35) as r:
            if up.urlparse(r.geturl()).scheme!="https": raise Stop("Unsafe redirect")
            data=r.read(limit+1)
        if len(data)>limit: raise Stop("Media or catalog exceeds size limit")
        return data
    except (ue.URLError,TimeoutError): raise Stop("Catalog/media download failed") from None
def catalog():
    html=get(SHOP).decode()
    match=re.search(r'API_URL:\s*"([^"]+)"',html)
    if not match or not match[1].startswith("https://script.google.com/"): raise Stop("Catalog source changed")
    retired=re.search(r'RETIRED_ARTICLES\s*=\s*new Set\s*\(\s*(\[[^\]]*\])',html)
    if "RETIRED_ARTICLES" in html and not retired: raise Stop("Retired SKU configuration changed")
    blocked=set(re.findall(r'["\']([^"\']+)["\']',retired[1])) if retired else set()
    data=json.loads(get(match[1]+"?action=catalog&t="+str(int(time.time()*1000))))
    if data.get("ok") is not True or not isinstance(data.get("items"),list): raise Stop("Catalog unavailable; refusing stale data")
    return list(catalog_rows(data["items"],blocked))

class Graph:
    def __init__(self):
        self.token=os.environ.get("META_ACCESS_TOKEN","")
        self.id=os.environ.get("META_IG_USER_ID","")
        self.version=os.environ.get("META_API_VERSION","")
        host=os.environ.get("META_GRAPH_HOST","graph.instagram.com")
        if host not in ("graph.instagram.com","graph.facebook.com") or not self.token or not self.id.isdigit() or not re.fullmatch(r"v\d+\.\d+",self.version): raise Stop("Meta credentials/version missing or invalid")
        self.base=f"https://{host}/{self.version}/"
    def call(self,path,params=None,post=False):
        if not re.fullmatch(r"[0-9]+(?:/[a-z_]+)?",path): raise Stop("Invalid API path")
        url=self.base+path
        encoded=up.urlencode(params or {}).encode()
        request=ur.Request(url if post else url+"?"+encoded.decode(),data=encoded if post else None,headers={"Authorization":"Bearer "+self.token,"Content-Type":"application/x-www-form-urlencoded"})
        try:
            with ur.urlopen(request,timeout=40) as resp: return json.loads(resp.read())
        except ue.HTTPError as e:
            try: err=json.loads(e.read()).get("error",{}); code=int(err.get("code",0)); sub=int(err.get("error_subcode",0))
            except Exception: code=sub=0
            raise Stop(f"Meta HTTP {e.code}, API code {code}/{sub}") from None
        except (ue.URLError,TimeoutError,ValueError): raise Stop("Meta request outcome uncertain") from None
    def verify(self):
        if self.call(self.id,{"fields":"username"}).get("username","").lower()!=ACCOUNT: raise Stop("Wrong Instagram account")
    def edge(self, name, fields):
        result=[]; after=None
        for _ in range(20):
            p={"fields":fields,"limit":100}
            if after: p["after"]=after
            j=self.call(self.id+"/"+name,p)
            if not isinstance(j.get("data"),list): raise Stop("Meta returned incomplete list")
            result+=j["data"]
            if not j.get("paging",{}).get("next"): return result
            after=j.get("paging",{}).get("cursors",{}).get("after")
            if not after: raise Stop("Graph pagination unavailable")
        raise Stop("Meta list exceeds verification budget")
    def remaining(self):
        j=self.call(self.id+"/content_publishing_limit",{"fields":"quota_usage,config"})
        try: q=j["data"][0]; return max(0,int(q["config"]["quota_total"])-int(q["quota_usage"]))
        except (KeyError,ValueError,TypeError,IndexError): raise Stop("Publishing quota not verified") from None
    def active_stories(self): return self.edge("stories","id,timestamp")
    def active(self): return len(self.active_stories())
    def latest_reel(self):
        # First page is returned newest-first; separately verify recent publisher journal.
        j=self.call(self.id+"/media",{"fields":"id,media_product_type,timestamp","limit":100})
        if not isinstance(j.get("data"),list): raise Stop("Recent reels unverified")
        times=[parse(x["timestamp"]) for x in j["data"] if x.get("media_product_type")=="REELS"]
        if not times: raise Stop("No recent reel timestamp verified; manual preflight required")
        return max(times)
    def create(self,kind,item):
        p={"media_type":"STORIES","image_url":item["media_url"]} if kind=="story" else {"media_type":"REELS","video_url":item["url"],"caption":item.get("caption",""),"share_to_feed":"true"}
        if kind=="reel" and item.get("cover_url"): p["cover_url"]=item["cover_url"]
        return self.call(self.id+"/media",p,True)["id"]
    def status(self,c): return self.call(c,{"fields":"status_code"}).get("status_code")
    def publish(self,c): return self.call(self.id+"/media_publish",{"creation_id":c},True)["id"]

class Journal:
    def __init__(self,path):
        self.path=path
        self.file=path/"journal.json"
        if not self.file.exists(): raise Stop("Initialize state branch and cutover first")
        self.data=json.loads(self.file.read_text())
        if self.data.get("account")!=ACCOUNT or self.data.get("schema")!=1: raise Stop("Wrong journal")
    def save(self):
        self.file.write_text(json.dumps(self.data,ensure_ascii=False,indent=2)+"\n")
        self.push()
    def git(self,*args):
        subprocess.run(["git","-C",str(self.path),*args],check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
    def push(self):
        try:
            self.git("add","journal.json","assets")
            if subprocess.run(["git","-C",str(self.path),"diff","--cached","--quiet"]).returncode==0:return
            self.git("commit","-m","Instagram publisher checkpoint")
            self.git("push","origin","HEAD:refs/heads/"+BRANCH)
        except subprocess.CalledProcessError: raise Stop("Durable state not saved; publication halted") from None
    def media(self,item):
        from PIL import Image, ImageOps, ImageDraw, ImageFont
        folder=self.path/"assets"; folder.mkdir(exist_ok=True)
        name=hashlib.sha256((item["key"]+item["url"]+str(item["price"])).encode()).hexdigest()[:24]+".jpg"
        im=Image.open(io.BytesIO(get(item["url"]))).convert("RGB")
        im.thumbnail((980,1250))
        bg=Image.new("RGB",(1080,1920),"#f7f3eb")
        bg.paste(im,((1080-im.width)//2,220+(1250-im.height)//2))
        d=ImageDraw.Draw(bg)
        font="/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
        def fit(text,maxw,size):
            while size>20:
                f=ImageFont.truetype(font,size)
                if d.textlength(text,font=f)<=maxw:return f
                size-=2
            return ImageFont.truetype(font,size)
        title=item["name"][:150]
        d.text((50,70),"AROMAOPT.PRO  •  ОПТ",font=fit("AROMAOPT.PRO  •  ОПТ",980,46),fill="#25211e")
        d.text((50,1510),title,font=fit(title,980,48),fill="#25211e")
        d.text((50,1610),f'{item["price"]:g} $  |  арт. {item["sku"]}  {item["volume"]}',font=fit(f'{item["price"]:g} $  |  арт. {item["sku"]}  {item["volume"]}',980,48),fill="#25211e")
        d.text((50,1770),"Оптовый каталог в профиле",font=fit("Оптовый каталог в профиле",980,44),fill="#25211e")
        bg.save(folder/name,quality=90)
        self.push()
        # Immutable filename; only catalog-derived public product data.
        return f"https://raw.githubusercontent.com/{os.environ['GITHUB_REPOSITORY']}/{BRANCH}/assets/{name}"

def execute(graph,journal,kind,item,slot,now):
    records=journal.data["records"]; key=item["key"]; record=records.get(key)
    if record and record["phase"]=="confirmed": return False
    if not record:
        if kind=="story": item=dict(item,media_url=journal.media(item))
        record=dict(kind=kind,phase="reserved",slot=slot,item=item,created=stamp(now))
        records[key]=record; journal.save()
    if record["phase"]=="reserved":
        record["container"]=graph.create(kind,record["item"])
        record["phase"]="container"; journal.save()
    cid=record["container"]
    if record["phase"]=="publishing":
        if graph.status(cid)=="PUBLISHED":
            record.update(phase="confirmed",confirmed=stamp(now)); journal.save(); return True
        raise Stop("Uncertain publish outcome; no repeated POST; inspect Meta manually")
    if record["phase"]!="container": raise Stop("Unknown journal phase")
    status=graph.status(cid)
    if status=="PUBLISHED":
        record.update(phase="confirmed",confirmed=stamp(now)); journal.save(); return True
    if status in ("ERROR","EXPIRED"):
        # No publish was attempted. Replace on later invocation, not repeated now.
        record["phase"]="reserved"; record.pop("container",None); journal.save()
        raise Stop("Container failed/expired before publish; retry later")
    if status!="FINISHED": raise Stop("Media still processing; resume on next tick")
    record["phase"]="publishing"; journal.save()
    media_id=graph.publish(cid)
    if graph.status(cid)!="PUBLISHED": raise Stop("Publish response received; awaiting independent confirmation")
    record.update(phase="confirmed",media_id=media_id,confirmed=stamp(now)); journal.save()
    return True

def run(graph,journal,now):
    graph.verify()
    if not journal.data.get("cutover_approved"): raise Stop("Cutover not approved")
    records=journal.data["records"]; current={k:story_slot(now) if k=="story" else reel_slot(now) for k in ("story","reel")}
    for key,record in list(records.items()):
        if record["phase"]=="confirmed": continue
        if record["phase"]=="publishing":
            execute(graph,journal,record["kind"],record["item"],record["slot"],now)
        elif record["slot"]!=current[record["kind"]]:
            # No publish attempt; discard stale reservation, never catch up past slots.
            del records[key]; journal.save()
    remain=graph.remaining()
    if due(now,"reel"):
        slot=current["reel"]; queue=journal.data.get("reels",[])
        used=any(r["kind"]=="reel" and r["slot"]==slot and r["phase"]=="confirmed" for r in records.values())
        if not used and remain:
            latest=graph.latest_reel()
            if now-latest>=dt.timedelta(hours=4):
                next_reel=next((x for x in queue if x.get("approved") is True and x["key"] not in records),None)
                pending=next((r["item"] for r in records.values() if r["kind"]=="reel" and r["slot"]==slot and r["phase"]!="confirmed"),None)
                try:
                    if pending or next_reel: execute(graph,journal,"reel",pending or next_reel,slot,now)
                    else: print("::warning::Reel queue empty: no duplicate published")
                except Stop as e: print("::warning::Reel pending:",e)
    if due(now,"story"):
        slot=current["story"]; stories=graph.active_stories(); active=len(stories); remain=graph.remaining()
        recent=sum(now-parse(x["timestamp"])<dt.timedelta(hours=2) for x in stories)
        count=sum(r["kind"]=="story" and r["slot"]==slot and r["phase"]=="confirmed" for r in records.values())
        count=max(count,recent)
        if story_budget(active,remain,count):
            candidates=catalog()
            pending=[r["item"] for r in records.values() if r["kind"]=="story" and r["slot"]==slot and r["phase"]!="confirmed"]
            available={x["key"]:x for x in candidates}
            for item in pending:
                if item["key"] not in available: raise Stop("Pending item no longer in stock; inspect reservation")
                if item["price"] != available[item["key"]]["price"]: raise Stop("Pending price changed; inspect reservation")
            fresh=[x for x in candidates if x["sku"] not in journal.data["seen_skus"] and x["key"] not in records]
            for item in (pending+fresh)[:story_budget(active,remain,count)]:
                try: execute(graph,journal,"story",item,slot,now)
                except Stop as e: print("::warning::Story pending:",e); break
    print("Tick complete; only journal confirmed records count as published.")

def main():
    ap=argparse.ArgumentParser(); ap.add_argument("--state",type=pathlib.Path); ap.add_argument("--preflight",action="store_true"); args=ap.parse_args()
    try:
        graph=Graph(); graph.verify()
        if args.preflight:
            print("Account verified; quota remaining:",graph.remaining(),"; active stories:",graph.active(),"; latest reel:",stamp(graph.latest_reel())); return
        if os.environ.get("PUBLISH_ENABLED")!="true": raise Stop("Publishing disabled")
        run(graph,Journal(args.state),dt.datetime.now(dt.timezone.utc))
    except Stop as e: print("STOP:",e); sys.exit(2)
    except Exception as e: print("STOP: unexpected",type(e).__name__); sys.exit(2)
if __name__=="__main__": main()
