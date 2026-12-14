"""
sync_to_dashboard.py  (نسخة بترفع عن طريق GitHub API بدل git)
يقرأ ملف الإكسل -> يعمل data.json -> يرفعه على GitHub (فيتحدّث الـ Dashboard).

التشغيل:
  python sync_to_dashboard.py          # مرة واحدة
  python sync_to_dashboard.py --watch  # يفضل شغال ويرفع أول ما تحفظ الإكسل

الرفع: لو فيه ملف token.txt جنب السكريبت (أو متغير GITHUB_TOKEN) بيرفع بالـ API
(مش محتاج git خالص ومعاه timeout فمبيعلقش). لو مفيش توكن بيرجع يستخدم git.
"""
import base64, glob, hashlib, json, os, shutil, subprocess, sys, tempfile, time
import urllib.request, urllib.error, datetime as dt

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ===================== الإعدادات =====================
EXCEL_NAME_PATTERN = "Database*.xlsx"   # بيختار أحدث ملف بالاسم ده في نفس الفولدر
SHEETS = ["Europe", "Africa", "Latin Amercain", "Local", "Orders"]
WATCH_EVERY = 5
SETTLE_SECONDS = 3
OWNER, REPO, BRANCH = "amrfathy201599-droid", "KPI-Technical-Dashboard", "main"
# فولدرات الإكسل: بيدوّر فيها كلها ويختار أحدث ملف (زوّد أي فولدر تاني لو عاوز)
EXCEL_FOLDERS = []   # الإكسل في نفس فولدر السكريبت (E:\DATABASE POWER BI Online Dashboard)
HTTP_TIMEOUT = 60                       # ثانية: أقصى انتظار لكل طلب (عشان مبيعلقش)
# =====================================================

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "data.json")

# ---------- الإكسل ----------
def find_excel():
    files = []
    for folder in EXCEL_FOLDERS + [HERE]:
        files += [f for f in glob.glob(os.path.join(folder, EXCEL_NAME_PATTERN))
                  if not os.path.basename(f).startswith("~$")]
    if not files:
        raise FileNotFoundError(f"مش لاقي ملف إكسل بالاسم {EXCEL_NAME_PATTERN} في: {EXCEL_FOLDERS + [HERE]}")
    return max(files, key=os.path.getmtime)

def clean(v):
    if isinstance(v, dt.datetime): return v.date().isoformat()
    if isinstance(v, dt.date):     return v.isoformat()
    if isinstance(v, bool):        return None
    if isinstance(v, (int, float)): return v
    if isinstance(v, str):
        s = v.strip()
        return s if s and s.lower() != "null" else None
    return None

def build(src):
    import openpyxl
    tmp = os.path.join(tempfile.gettempdir(), "_crs_copy.xlsx")
    shutil.copy2(src, tmp)
    wb = openpyxl.load_workbook(tmp, data_only=True, read_only=True)
    sheets = {}
    for name in SHEETS:
        if name not in wb.sheetnames:
            print(f"  ! الشيت '{name}' مش موجود في الملف - هيتحط فاضي")
            sheets[name] = {"heads": ["Name", "Date"], "rows": []}
            continue
        it = wb[name].iter_rows(values_only=True)
        heads = [str(h) if h is not None else "" for h in next(it)]
        while heads and heads[-1] == "":
            heads.pop()
        n = len(heads); rows = []
        for r in it:
            nm, d = r[0], r[1] if len(r) > 1 else None
            if nm is None or d is None: continue
            row = [clean(x) for x in (list(r) + [None] * n)[:n]]
            row[0] = str(nm).strip()
            if not row[0]: continue
            while len(row) > 2 and row[-1] is None: row.pop()
            rows.append(row)
        sheets[name] = {"heads": heads, "rows": rows}
        print(f"  {name}: {len(rows)} صف")
    wb.close()
    return sheets

# ---------- الرفع بالـ API ----------
def get_token():
    t = os.environ.get("GITHUB_TOKEN", "").strip()
    if not t:
        p = os.path.join(HERE, "token.txt")
        if os.path.exists(p):
            with open(p, encoding="utf-8") as f:
                t = f.read().strip()
    return t

def api(token, method, path, payload=None):
    req = urllib.request.Request(
        "https://api.github.com" + path, method=method,
        data=json.dumps(payload).encode() if payload is not None else None,
        headers={"Authorization": "Bearer " + token,
                 "Accept": "application/vnd.github+json",
                 "User-Agent": "crs-sync",
                 "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as r:
        return json.loads(r.read().decode("utf-8"))

def blob_sha(data):
    return hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()

def api_upload(token):
    with open(OUT, "rb") as f:
        data = f.read()
    path = f"/repos/{OWNER}/{REPO}/contents/data.json"
    for attempt in range(1, 4):
        try:
            sha = None
            try:
                sha = api(token, "GET", f"{path}?ref={BRANCH}")["sha"]
            except urllib.error.HTTPError as e:
                if e.code != 404: raise
            if sha == blob_sha(data):
                print("  ✅ GitHub عنده نفس النسخة بالفعل.")
                return True
            payload = {"message": "update data " + time.strftime("%Y-%m-%d %H:%M"),
                       "content": base64.b64encode(data).decode(), "branch": BRANCH}
            if sha: payload["sha"] = sha
            api(token, "PUT", path, payload)
            print("  ✅ اترفع على GitHub")
            return True
        except urllib.error.HTTPError as e:
            msg = e.read().decode("utf-8", "replace")[:200]
            if e.code in (401, 403):
                print(f"  ❌ التوكن مرفوض ({e.code}). اتأكد من صلاحية Contents: Read and write.\n  {msg}")
                return False
            print(f"  ! محاولة {attempt}: HTTP {e.code} {msg}")
        except Exception as e:
            print(f"  ! محاولة {attempt}: {e}")
        time.sleep(3)
    print("  ❌ فشل الرفع بعد 3 محاولات - هحاول تاني مع الحفظ الجاي.")
    return False

# ---------- الرفع بـ git (احتياطي) ----------
def sh(*cmd):
    try:
        return subprocess.run(cmd, cwd=HERE, capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=120)
    except subprocess.TimeoutExpired:
        return subprocess.CompletedProcess(cmd, 1, "", "timeout بعد 120 ثانية")

def git_upload():
    if not os.path.isdir(os.path.join(HERE, ".git")):
        print("  (مفيش Git ولا token.txt - ارفع data.json يدوي)"); return False
    sh("git", "add", "data.json")
    c = sh("git", "commit", "-m", "update data " + time.strftime("%Y-%m-%d %H:%M"))
    p = sh("git", "push")
    if p.returncode != 0:
        sh("git", "pull", "--rebase", "--autostash", "-X", "theirs")
        p = sh("git", "push")
    ok = p.returncode == 0
    print("  ✅ اترفع على GitHub" if ok else "  ❌ فشل الرفع:\n" + p.stderr)
    return ok

def upload():
    t = get_token()
    return api_upload(t) if t else git_upload()

# ---------- الدورة ----------
def run_once():
    src = find_excel()
    print(time.strftime("[%H:%M:%S]"), "قراءة:", os.path.basename(src))
    sheets = build(src)
    body = json.dumps(sheets, ensure_ascii=False, separators=(",", ":"))
    changed = True
    if os.path.exists(OUT):
        try:
            with open(OUT, encoding="utf-8") as fh:
                old = json.load(fh)
            changed = json.dumps(old["sheets"], ensure_ascii=False, separators=(",", ":")) != body
        except Exception:
            pass
    if changed:
        with open(OUT, "w", encoding="utf-8") as f:
            f.write('{"updated":%d,"sheets":%s}' % (int(time.time() * 1000), body))
        print("  تم تحديث data.json")
    else:
        print("  مفيش تغيير في البيانات (هتأكد إن GitHub عنده آخر نسخة).")
    return upload()

def signature():
    f = find_excel()
    return (f, os.path.getmtime(f), os.path.getsize(f))

if __name__ == "__main__":
    if "--watch" in sys.argv:
        last = None; failed = False
        print("وضع المراقبة شغال - سيبه مفتوح. (Ctrl+C للإيقاف)")
        while True:
            try:
                sig = signature()
                if sig != last or failed:
                    time.sleep(SETTLE_SECONDS)
                    sig2 = signature()
                    if sig2 != sig:
                        continue
                    last = sig2
                    failed = not run_once()
                    if failed:
                        time.sleep(30)   # لو الرفع فشل نعيد المحاولة كل 30 ثانية
            except Exception as e:
                print("خطأ:", e)
            time.sleep(WATCH_EVERY)
    else:
        run_once()
