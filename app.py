import os,re,io,csv,json,sqlite3,logging
from datetime import datetime,timezone
from urllib.parse import urlparse
from functools import wraps
import requests
from flask import Flask,render_template,request,jsonify,session,send_file
from openpyxl import Workbook

NAME="V.T Instagram Extractor"
DB=os.environ.get("DATABASE_PATH",os.path.join(os.environ.get("DATA_DIR","."),"vt_instagram.db"))
VER=os.environ.get("META_GRAPH_VERSION","v27.0")
BASE="https://graph.facebook.com/"+VER
logging.basicConfig(level=logging.INFO)
log=logging.getLogger("vt")
app=Flask(__name__)
app.secret_key=os.environ.get("SECRET_KEY","replace-me-before-deploy")
app.config["MAX_CONTENT_LENGTH"]=8*1024*1024

def now(): return datetime.now(timezone.utc).isoformat(timespec="seconds")
def conn():
 os.makedirs(os.path.dirname(DB) or ".",exist_ok=True)
 c=sqlite3.connect(DB,timeout=30); c.row_factory=sqlite3.Row; c.execute("PRAGMA foreign_keys=ON"); return c
def init():
 with conn() as c:
  c.executescript("""
  CREATE TABLE IF NOT EXISTS projects(id INTEGER PRIMARY KEY,name TEXT,created_at TEXT);
  CREATE TABLE IF NOT EXISTS posts(id INTEGER PRIMARY KEY,project_id INTEGER,shortcode TEXT,permalink TEXT UNIQUE,media_id TEXT,owner TEXT,caption TEXT,media_type TEXT,comments_count INTEGER DEFAULT 0,created_at TEXT,checked_at TEXT);
  CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY,username TEXT UNIQUE,full_name TEXT DEFAULT '',profile_url TEXT DEFAULT '',first_seen TEXT,last_seen TEXT,activity_score INTEGER DEFAULT 0);
  CREATE TABLE IF NOT EXISTS comments(id INTEGER PRIMARY KEY,comment_id TEXT UNIQUE,post_id INTEGER,user_id INTEGER,username TEXT,text TEXT,created_at TEXT,likes INTEGER DEFAULT 0,sentiment TEXT,FOREIGN KEY(post_id) REFERENCES posts(id),FOREIGN KEY(user_id) REFERENCES users(id));
  CREATE TABLE IF NOT EXISTS snapshots(id INTEGER PRIMARY KEY,post_id INTEGER,comments_count INTEGER,captured_at TEXT);
  CREATE TABLE IF NOT EXISTS operations(id INTEGER PRIMARY KEY,kind TEXT,status TEXT,details TEXT,created_at TEXT);
  """)
  if not c.execute("SELECT COUNT(*) FROM projects").fetchone()[0]: c.execute("INSERT INTO projects VALUES(1,'پروژه اول',?)",(now(),))
def admin(fn):
 @wraps(fn)
 def w(*a,**k):
  if not session.get("admin"): return jsonify(ok=False,error="ابتدا وارد پنل مدیریت شو."),401
  return fn(*a,**k)
 return w
def token(): return os.environ.get("META_ACCESS_TOKEN","").strip()
def graph(path,params=None):
 if not token(): raise RuntimeError("توکن رسمی Meta تنظیم نشده است.")
 p=dict(params or {}); p["access_token"]=token()
 r=requests.get(BASE+"/"+path.lstrip("/"),params=p,timeout=30); d=r.json()
 if not r.ok or "error" in d: raise RuntimeError("خطای Meta API: "+d.get("error",{}).get("message","HTTP "+str(r.status_code)))
 return d
def shortcode(url):
 p=urlparse(url.strip())
 if p.hostname not in ("instagram.com","www.instagram.com","m.instagram.com"): raise ValueError("لینک معتبر instagram.com وارد کن.")
 m=re.match(r"^/(p|reel|tv)/([A-Za-z0-9_-]+)/?",p.path)
 if not m: raise ValueError("لینک باید مربوط به پست یا ریلز باشد.")
 return m.group(2)
def sentiment(s):
 t=(s or "").lower(); pos=["عالی","خوب","زیبا","ممنون","دوست","❤️","😍","👏","آفرین","درود","بهترین"]; neg=["بد","افتضاح","ضعیف","متأسف","دروغ","نفرت","اشتباه","مزخرف","😡","👎"]
 a=sum(t.count(x) for x in pos); b=sum(t.count(x) for x in neg)
 return "مثبت" if a>b else "منفی" if b>a else "خنثی" if a or b else "نامشخص"
def media_by_link(link):
 aid=os.environ.get("META_IG_USER_ID","").strip()
 if not aid: raise RuntimeError("شناسه حساب حرفه‌ای META_IG_USER_ID تنظیم نشده است.")
 d=graph(aid+"/media",{"fields":"id,caption,media_type,permalink,timestamp,comments_count","limit":100}); pages=0
 while True:
  for x in d.get("data",[]):
   if x.get("permalink","").rstrip("/") == link.rstrip("/"): return x
  nxt=d.get("paging",{}).get("next")
  if not nxt or pages>=9: break
  r=requests.get(nxt,timeout=30); d=r.json(); pages+=1
  if not r.ok or "error" in d: break
 raise RuntimeError("این لینک در رسانه‌های حساب حرفه‌ای متصل‌شده پیدا نشد. فقط رسانه‌های متعلق به حساب متصل پشتیبانی می‌شوند.")
def save_media(m,project_id,limit):
 with conn() as c:
  try: sc=shortcode(m.get("permalink",""))
  except: sc=""
  c.execute("""INSERT INTO posts(project_id,shortcode,permalink,media_id,owner,caption,media_type,comments_count,created_at,checked_at)
  VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(permalink) DO UPDATE SET media_id=excluded.media_id,comments_count=excluded.comments_count,checked_at=excluded.checked_at""",
  (project_id,sc,m.get("permalink",""),m.get("id",""),os.environ.get("META_IG_USERNAME",""),m.get("caption",""),m.get("media_type",""),int(m.get("comments_count") or 0),m.get("timestamp",""),now()))
  pid=c.execute("SELECT id FROM posts WHERE permalink=?",(m.get("permalink",""),)).fetchone()["id"]
 d=graph(m["id"]+"/comments",{"fields":"id,text,timestamp,username,like_count","limit":100})
 items=d.get("data",[])
 while d.get("paging",{}).get("next") and len(items)<limit:
  r=requests.get(d["paging"]["next"],timeout=30); d=r.json()
  if not r.ok or "error" in d: break
  items.extend(d.get("data",[]))
 items=items[:limit]
 with conn() as c:
  for x in items:
   u=(x.get("username") or x.get("from",{}).get("username") or "ناشناس").strip(); t=now()
   c.execute("INSERT OR IGNORE INTO users(username,first_seen,last_seen,activity_score) VALUES(?,?,?,0)",(u,t,t))
   c.execute("UPDATE users SET last_seen=?,activity_score=activity_score+1 WHERE username=?",(t,u))
   uid=c.execute("SELECT id FROM users WHERE username=?",(u,)).fetchone()["id"]
   cid=str(x.get("id") or (str(pid)+u+str(x.get("timestamp",""))+str(x.get("text",""))[:30]))
   c.execute("INSERT OR IGNORE INTO comments(comment_id,post_id,user_id,username,text,created_at,likes,sentiment) VALUES(?,?,?,?,?,?,?,?)",(cid,pid,uid,u,x.get("text",""),x.get("timestamp",""),int(x.get("like_count") or 0),sentiment(x.get("text",""))))
  c.execute("INSERT INTO snapshots(post_id,comments_count,captured_at) VALUES(?,?,?)",(pid,int(m.get("comments_count") or 0),now()))
 return pid,len(items)
@app.get("/")
def index(): return render_template("index.html")
@app.get("/api/health")
def health(): return jsonify(ok=True,service=NAME,meta_configured=bool(token() and os.environ.get("META_IG_USER_ID")),telegram_configured=bool(os.environ.get("TELEGRAM_BOT_TOKEN") and os.environ.get("TELEGRAM_CHAT_ID")))
@app.post("/api/login")
def login():
 pw=os.environ.get("ADMIN_PASSWORD",""); supplied=str((request.get_json(silent=True) or {}).get("password",""))
 if not pw: return jsonify(ok=False,error="ADMIN_PASSWORD در تنظیمات سرور تعیین نشده است."),503
 if supplied!=pw: return jsonify(ok=False,error="رمز عبور نادرست است."),403
 session["admin"]=True; return jsonify(ok=True)
@app.post("/api/logout")
def logout(): session.clear(); return jsonify(ok=True)
@app.get("/api/summary")
@admin
def summary():
 with conn() as c:
  return jsonify(ok=True,posts=c.execute("SELECT COUNT(*) FROM posts").fetchone()[0],comments=c.execute("SELECT COUNT(*) FROM comments").fetchone()[0],users=c.execute("SELECT COUNT(*) FROM users").fetchone()[0],projects=[dict(x) for x in c.execute("SELECT * FROM projects")],recent=[dict(x) for x in c.execute("SELECT * FROM operations ORDER BY id DESC LIMIT 8")])
@app.post("/api/extract")
@admin
def extract():
 d=request.get_json(silent=True) or {}; urls=d.get("urls") or ([d.get("url")] if d.get("url") else [])
 urls=[x.strip() for x in urls if isinstance(x,str) and x.strip()]
 if not urls: return jsonify(ok=False,error="حداقل یک لینک وارد کن."),400
 if len(urls)>30: return jsonify(ok=False,error="حداکثر ۳۰ لینک در هر نوبت."),400
 limit=min(max(int(d.get("limit") or 500),1),1000); results=[]
 for link in urls:
  try: shortcode(link); m=media_by_link(link); pid,n=save_media(m,int(d.get("project_id") or 1),limit); results.append(dict(url=link,ok=True,post_id=pid,count=n))
  except Exception as e: results.append(dict(url=link,ok=False,error=str(e)))
 status="success" if all(x["ok"] for x in results) else "partial"
 with conn() as c: c.execute("INSERT INTO operations(kind,status,details,created_at) VALUES(?,?,?,?)",("استخراج گروهی",status,json.dumps(results,ensure_ascii=False),now()))
 return jsonify(ok=True,results=results,success_count=sum(x["ok"] for x in results),failed_count=sum(not x["ok"] for x in results))
@app.post("/api/followers")
@admin
def followers():
 return jsonify(ok=False,error="API رسمی اینستاگرام فهرست فالوورهای حساب‌های دلخواه را ارائه نمی‌کند. می‌توانی فایل خروجی متعلق به حساب خودت را از بخش واردسازی ثبت کنی."),501
@app.get("/api/posts")
@admin
def posts():
 with conn() as c: return jsonify(ok=True,posts=[dict(x) for x in c.execute("SELECT * FROM posts ORDER BY id DESC")])
@app.get("/api/comments")
@admin
def comments():
 pid=request.args.get("post_id")
 with conn() as c:
  q="SELECT comments.*,posts.permalink FROM comments JOIN posts ON posts.id=comments.post_id"; args=[]
  if pid: q+=" WHERE post_id=?"; args=[pid]
  return jsonify(ok=True,comments=[dict(x) for x in c.execute(q+" ORDER BY comments.id DESC LIMIT 5000",args)])
@app.get("/api/users")
@admin
def users():
 q=request.args.get("q","")
 with conn() as c: return jsonify(ok=True,users=[dict(x) for x in c.execute("SELECT * FROM users WHERE username LIKE ? ORDER BY activity_score DESC LIMIT 2000",("%"+q+"%",))])
@app.get("/api/compare")
@admin
def compare():
 ids=[int(x) for x in request.args.get("post_ids","").split(",") if x.isdigit()]
 if len(ids)<2: return jsonify(ok=False,error="شناسه حداقل دو پست را وارد کن."),400
 marks=",".join("?"*len(ids))
 with conn() as c:
  rows=c.execute("SELECT username,COUNT(DISTINCT post_id) post_count,GROUP_CONCAT(DISTINCT post_id) posts FROM comments WHERE post_id IN ("+marks+") GROUP BY username HAVING COUNT(DISTINCT post_id)>=2 ORDER BY post_count DESC",ids)
  result=[dict(x) for x in rows]
 return jsonify(ok=True,common_users=result,count=len(result))
@app.get("/api/analysis")
@admin
def analysis():
 pid=request.args.get("post_id")
 with conn() as c:
  args=[]; where=""
  if pid: where=" WHERE post_id=?"; args=[pid]
  sentiments={x["sentiment"]:x["n"] for x in c.execute("SELECT sentiment,COUNT(*) n FROM comments"+where+" GROUP BY sentiment",args)}
  top=[dict(x) for x in c.execute("SELECT username,COUNT(*) n FROM comments"+where+" GROUP BY username ORDER BY n DESC LIMIT 10",args)]
  words={}; stop=set("برای این اون من شما است هست که از به با در را و یا اما اگر هم چه می کنه کرد".split())
  for row in c.execute("SELECT text FROM comments"+where,args):
   for w in re.findall(r"[\\wآ-ی]{3,}",row["text"] or ""):
    if w not in stop: words[w]=words.get(w,0)+1
  tw=sorted([{"word":k,"count":v} for k,v in words.items()],key=lambda x:x["count"],reverse=True)[:30]
 return jsonify(ok=True,sentiments=sentiments,top_users=top,top_words=tw,note="تحلیل احساسات محلی و تقریبی است.")
@app.post("/api/import")
@admin
def import_data():
 f=request.files.get("file")
 if not f: return jsonify(ok=False,error="فایل CSV یا JSON انتخاب کن."),400
 try:
  raw=f.read().decode("utf-8-sig"); data=json.loads(raw) if f.filename.lower().endswith(".json") else list(csv.DictReader(io.StringIO(raw)))
  if isinstance(data,dict): data=data.get("comments",data.get("followers",data.get("data",[])))
  if not isinstance(data,list): raise ValueError("ساختار فایل قابل‌شناسایی نیست.")
  with conn() as c:
   c.execute("INSERT OR IGNORE INTO posts(project_id,permalink,owner,media_type,created_at,checked_at) VALUES(1,?,?,?, ?,?)",("import:"+f.filename,"واردسازی مجاز","IMPORT",now(),now()))
   pid=c.execute("SELECT id FROM posts WHERE permalink=?",("import:"+f.filename,)).fetchone()["id"]
   for x in data:
    if not isinstance(x,dict): continue
    if "text" in x:
     u=str(x.get("username") or "ناشناس").lstrip("@"); t=now()
     c.execute("INSERT OR IGNORE INTO users(username,first_seen,last_seen) VALUES(?,?,?)",(u,t,t)); uid=c.execute("SELECT id FROM users WHERE username=?",(u,)).fetchone()["id"]
     cid=str(x.get("id") or (pid+len(str(x.get("text"))).__str__()+u))
     c.execute("INSERT OR IGNORE INTO comments(comment_id,post_id,user_id,username,text,created_at,likes,sentiment) VALUES(?,?,?,?,?,?,?,?)",(cid,pid,uid,u,x.get("text",""),x.get("timestamp",x.get("date","")),int(x.get("likes",0) or 0),sentiment(x.get("text",""))))
    elif x.get("username"):
     u=str(x["username"]).lstrip("@"); t=now()
     c.execute("INSERT OR IGNORE INTO users(username,full_name,profile_url,first_seen,last_seen) VALUES(?,?,?,?,?)",(u,x.get("full_name",""),x.get("profile_url",""),t,t))
  return jsonify(ok=True,imported=len(data))
 except Exception as e: return jsonify(ok=False,error=str(e)),400
@app.get("/api/export.xlsx")
@admin
def export():
 kind=request.args.get("kind","comments")
 with conn() as c:
  if kind=="users": rows=c.execute("SELECT username,full_name,profile_url,first_seen,last_seen,activity_score FROM users"); heads=["نام کاربری","نام نمایشی","پروفایل","اولین مشاهده","آخرین مشاهده","امتیاز"]
  else: rows=c.execute("SELECT username,text,created_at,likes,sentiment FROM comments"); heads=["نام کاربری","متن","تاریخ","لایک","تحلیل"]
  wb=Workbook(); ws=wb.active; ws.title="V.T"; ws.append(heads)
  for r in rows: ws.append(list(r))
 bio=io.BytesIO(); wb.save(bio); bio.seek(0)
 return send_file(bio,as_attachment=True,download_name="VT_"+kind+".xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
@app.post("/api/telegram/<kind>")
@admin
def telegram(kind):
 tok=os.environ.get("TELEGRAM_BOT_TOKEN",""); chat=os.environ.get("TELEGRAM_CHAT_ID","")
 if not tok or not chat: return jsonify(ok=False,error="TELEGRAM_BOT_TOKEN و TELEGRAM_CHAT_ID تنظیم نشده‌اند."),400
 if kind=="test": msg="اتصال ربات به V.T Instagram Extractor برقرار است."
 else:
  with conn() as c: p=c.execute("SELECT COUNT(*) FROM posts").fetchone()[0]; cm=c.execute("SELECT COUNT(*) FROM comments").fetchone()[0]; u=c.execute("SELECT COUNT(*) FROM users").fetchone()[0]
  msg=f"گزارش V.T Instagram\\nپست‌ها: {p}\\nکامنت‌ها: {cm}\\nکاربران یکتا: {u}"
 r=requests.post("https://api.telegram.org/bot"+tok+"/sendMessage",json={"chat_id":chat,"text":msg},timeout=20); d=r.json()
 return jsonify(ok=bool(d.get("ok")),error=d.get("description"))
def do_monitor():
 with conn() as c: tracked=c.execute("SELECT * FROM posts WHERE media_id IS NOT NULL AND media_id!=''").fetchall()
 changes=[]
 for post in tracked:
  try:
   m=graph(post["media_id"],{"fields":"id,comments_count"}); count=int(m.get("comments_count") or 0)
   with conn() as c:
    prev=c.execute("SELECT comments_count FROM snapshots WHERE post_id=? ORDER BY id DESC LIMIT 1",(post["id"],)).fetchone()
    old=prev["comments_count"] if prev else None
    c.execute("INSERT INTO snapshots(post_id,comments_count,captured_at) VALUES(?,?,?)",(post["id"],count,now()))
   if old is not None and old!=count: changes.append({"post_id":post["id"],"before":old,"after":count,"delta":count-old})
  except Exception as e: changes.append({"post_id":post["id"],"error":str(e)})
 with conn() as c: c.execute("INSERT INTO operations(kind,status,details,created_at) VALUES(?,?,?,?)",("پایش دوره‌ای","success",json.dumps(changes,ensure_ascii=False),now()))
 if changes and os.environ.get("TELEGRAM_BOT_TOKEN") and os.environ.get("TELEGRAM_CHAT_ID"):
  try: requests.post("https://api.telegram.org/bot"+os.environ["TELEGRAM_BOT_TOKEN"]+"/sendMessage",json={"chat_id":os.environ["TELEGRAM_CHAT_ID"],"text":"تغییرات V.T:\\n"+json.dumps(changes,ensure_ascii=False)[:3000]},timeout=20)
  except Exception: log.exception("Telegram notify failed")
 return {"checked":len(tracked),"changes":changes}
@app.post("/api/monitor")
@admin
def monitor(): return jsonify(ok=True,**do_monitor(),note="برای اجرای خودکار باید Cron Job روی میزبان تنظیم شود.")
@app.post("/api/cron/monitor")
def cron_monitor():
 if not os.environ.get("CRON_SECRET") or request.headers.get("X-Cron-Secret")!=os.environ.get("CRON_SECRET"): return jsonify(ok=False,error="دسترسی غیرمجاز"),403
 return jsonify(ok=True,**do_monitor())
init()
if __name__=="__main__": app.run(host="0.0.0.0",port=int(os.environ.get("PORT","8080")))
