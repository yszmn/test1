# -*- coding: utf-8 -*-
"""机要文件管理工具 - 试用版后端 (Flask + SQLite)。仅监听 127.0.0.1。"""
import os, io, re, sys, json, uuid, time, base64, sqlite3, hashlib, secrets, threading, webbrowser
from datetime import datetime
from flask import Flask, request, jsonify, send_file, send_from_directory, abort
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
import openpyxl
import sheet as sheetmod
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH

FROZEN = getattr(sys, "frozen", False)
BASE = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))  # 静态资源位置
APPDIR = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
DATA = os.environ.get("JY_DATA", os.path.join(APPDIR, "data"))  # 数据放在 exe 同目录
FILES = os.path.join(DATA, "files")
os.makedirs(FILES, exist_ok=True)
DB = os.path.join(DATA, "jiyao.db")
IDLE_LOCK = 600  # 空闲自动锁定(秒)
LEVELS = ["内部", "秘密", "机密"]

app = Flask(__name__, static_folder=os.path.join(BASE, "static"), static_url_path="")
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024
_lock = threading.RLock()
KEYS = {}  # ledger_id -> (dek, last_active)


# ---------------- 数据库 ----------------
def db():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c


def q(sql, args=(), one=False):
    with _lock, db() as c:
        r = c.execute(sql, args).fetchall()
    return (r[0] if r else None) if one else r


def x(sql, args=()):
    with _lock, db() as c:
        cur = c.execute(sql, args)
        return cur.lastrowid


CORE_IN = [("doc_no", "文号", "text", 1), ("title", "标题", "text", 1),
           ("unit", "来文单位", "text", 0), ("doc_date", "收文日期", "date", 0),
           ("handler", "承办人", "text", 0), ("opinion", "办理意见", "textarea", 0)]
CORE_OUT = [("doc_no", "文号", "text", 1), ("title", "标题", "text", 1),
            ("unit", "发文单位", "text", 0), ("doc_date", "发文日期", "date", 0),
            ("signer", "签发人", "text", 0), ("to", "主送", "text", 0),
            ("copies", "份数", "number", 0)]
SECRET_EXTRA = [("secret_level", "密级", "select", 1), ("copy_no", "份号", "text", 0),
                ("retention", "保密期限", "text", 0)]


def init_db():
    with _lock, db() as c:
        c.executescript("""
        create table if not exists ledger(id integer primary key, name text, direction text, kind text,
            salt blob, dek_pw blob, salt_rk blob, dek_rk blob, ready integer default 0);
        create table if not exists field_def(id integer primary key, ledger_id int, key text, label text,
            type text, options text default '', required int default 0, order_no int default 0, is_core int default 0);
        create table if not exists record(id integer primary key, ledger_id int, seq int, data text, created_at text,
            archive_status text default '未归档');
        create table if not exists attachment(id integer primary key, record_id int, type text, store text,
            name text, sha256 text, size int, created_at text);
        create table if not exists circulation(id integer primary key, no text, purpose text, kind text,
            max_level text, readers text, record_ids text, created_at text);
        create table if not exists org_item(id integer primary key, kind text, name text, order_no int);
        create table if not exists audit(id integer primary key, ts text, action text, detail text);
        """)
        if not c.execute("select 1 from ledger").fetchone():
            for name, d, k in [("公开收文台账", "in", "public"), ("公开发文台账", "out", "public"),
                               ("密件收文台账", "in", "secret"), ("密件发文台账", "out", "secret")]:
                lid = c.execute("insert into ledger(name,direction,kind,ready) values(?,?,?,?)",
                                (name, d, k, 1 if k == "public" else 0)).lastrowid
                fields = list(CORE_IN if d == "in" else CORE_OUT)
                if k == "secret":
                    fields = fields[:2] + [(a, b, cc, e) for a, b, cc, e in SECRET_EXTRA] + fields[2:]
                for i, (key, label, typ, req) in enumerate(fields):
                    opts = ",".join(LEVELS) if key == "secret_level" else ""
                    c.execute("insert into field_def(ledger_id,key,label,type,options,required,order_no,is_core) "
                              "values(?,?,?,?,?,?,?,1)", (lid, key, label, typ, opts, req, i))


    # 迁移:承办单需要"页数"字段;内置领导/部门清单
    with _lock, db() as c:
        for L in c.execute("select id from ledger").fetchall():
            if not c.execute("select 1 from field_def where ledger_id=? and key='pages'", (L["id"],)).fetchone():
                o = c.execute("select max(order_no) m from field_def where ledger_id=?", (L["id"],)).fetchone()["m"] or 0
                c.execute("insert into field_def(ledger_id,key,label,type,required,order_no,is_core) values(?,?,?,?,0,?,1)",
                          (L["id"], "pages", "页数", "number", o + 1))
        if not c.execute("select 1 from org_item").fetchone():
            for kind, names in (("leader", DEF_LEADERS), ("dept", DEF_DEPTS)):
                for i, n in enumerate(names):
                    c.execute("insert into org_item(kind,name,order_no) values(?,?,?)", (kind, n, i))


DEF_LEADERS = ["魏鹏威", "朱维宝", "徐国庆", "曹首明", "马楠", "张悦"]
DEF_DEPTS = ["综合管理部", "经营发展部", "人力资源与党群工作部", "财务部", "科研保障部", "安全质量部",
             "保卫保障部", "航天思政科教中心", "信息科技部", "资产运营与技术服务部", "工会"]


def audit(action, detail=""):
    x("insert into audit(ts,action,detail) values(?,?,?)",
      (datetime.now().strftime("%F %T"), action, detail))


# ---------------- 加密 ----------------
def kdf(secret: str, salt: bytes) -> bytes:
    return hashlib.scrypt(secret.encode(), salt=salt, n=2 ** 14, r=8, p=1, dklen=32)


def enc(key, data: bytes) -> bytes:
    n = os.urandom(12)
    return n + AESGCM(key).encrypt(n, data, None)


def dec(key, blob: bytes) -> bytes:
    return AESGCM(key).decrypt(blob[:12], blob[12:], None)


def new_recovery_key():
    raw = base64.b32encode(os.urandom(20)).decode()  # 32 字符
    return "-".join(raw[i:i + 4] for i in range(0, 32, 4))


def norm_rk(s):
    return re.sub(r"[^A-Z2-7]", "", s.upper())


def get_ledger(lid):
    r = q("select * from ledger where id=?", (lid,), one=True)
    if not r:
        abort(404)
    return r


def dek_of(lid):
    """返回台账数据密钥;公开台账返回 None;密件未解锁则 403。"""
    L = get_ledger(lid)
    if L["kind"] == "public":
        return None
    k = KEYS.get(lid)
    if not k or time.time() - k[1] > IDLE_LOCK:
        KEYS.pop(lid, None)
        abort(403, "台账已锁定")
    KEYS[lid] = (k[0], time.time())
    return k[0]


def is_unlocked(lid):
    k = KEYS.get(lid)
    return bool(k and time.time() - k[1] <= IDLE_LOCK)


@app.errorhandler(403)
@app.errorhandler(404)
@app.errorhandler(400)
def err(e):
    return jsonify(error=getattr(e, "description", str(e))), e.code


# ---------------- 记录读写 ----------------
def pack(lid, d):
    raw = json.dumps(d, ensure_ascii=False).encode()
    k = dek_of(lid)
    return "E:" + base64.b64encode(enc(k, raw)).decode() if k else raw.decode()


def unpack(lid, s, key):
    if s.startswith("E:"):
        return json.loads(dec(key, base64.b64decode(s[2:])).decode())
    return json.loads(s)


def rec_dict(row, key):
    d = unpack(row["ledger_id"], row["data"], key)
    return {"id": row["id"], "seq": row["seq"], "created_at": row["created_at"],
            "archive_status": row["archive_status"], "data": d,
            "att": [{"id": a["id"], "type": a["type"], "name": _aname(a, key), "size": a["size"]}
                    for a in q("select * from attachment where record_id=?", (row["id"],))]}


def _aname(a, key):
    n = a["name"]
    if n.startswith("E:"):
        return dec(key, base64.b64decode(n[2:])).decode()
    return n


def next_seq(lid):
    r = q("select max(seq) m from record where ledger_id=?", (lid,), one=True)
    return (r["m"] or 0) + 1


# ---------------- API: 台账 ----------------
@app.route("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.get("/api/ledgers")
def api_ledgers():
    out = []
    for L in q("select * from ledger order by id"):
        secret = L["kind"] == "secret"
        item = {"id": L["id"], "direction": L["direction"], "kind": L["kind"],
                "ready": bool(L["ready"]), "unlocked": (not secret) or is_unlocked(L["id"]),
                "name": L["name"]}
        if secret and not item["unlocked"]:
            item["count"] = None
        else:
            item["count"] = q("select count(*) c from record where ledger_id=?", (L["id"],), one=True)["c"]
        out.append(item)
    return jsonify(out)


@app.post("/api/ledgers/<int:lid>/setup")
def api_setup(lid):
    L = get_ledger(lid)
    pw = (request.json or {}).get("password", "")
    if L["kind"] != "secret" or L["ready"]:
        abort(400, "无需设置")
    if len(pw) < 6:
        abort(400, "管理密码至少 6 位")
    dek = os.urandom(32)
    rk = new_recovery_key()
    s1, s2 = os.urandom(16), os.urandom(16)
    x("update ledger set salt=?,dek_pw=?,salt_rk=?,dek_rk=?,ready=1 where id=?",
      (s1, enc(kdf(pw, s1), dek), s2, enc(kdf(norm_rk(rk), s2), dek), lid))
    KEYS[lid] = (dek, time.time())
    audit("设置密件台账密码", f"ledger={lid}")
    return jsonify(recovery_key=rk)


@app.post("/api/ledgers/<int:lid>/unlock")
def api_unlock(lid):
    L = get_ledger(lid)
    pw = (request.json or {}).get("password", "")
    if not L["ready"]:
        abort(400, "尚未设置密码")
    time.sleep(0.3)
    try:
        dek = dec(kdf(pw, L["salt"]), L["dek_pw"])
    except Exception:
        audit("解锁失败", f"ledger={lid}")
        abort(403, "密码错误")
    KEYS[lid] = (dek, time.time())
    audit("解锁", f"ledger={lid}")
    return jsonify(ok=True)


@app.post("/api/ledgers/<int:lid>/lock")
def api_lock(lid):
    KEYS.pop(lid, None)
    return jsonify(ok=True)


@app.post("/api/ledgers/<int:lid>/recover")
def api_recover(lid):
    L = get_ledger(lid)
    j = request.json or {}
    new_pw = j.get("new_password", "")
    if len(new_pw) < 6:
        abort(400, "新密码至少 6 位")
    time.sleep(0.5)
    try:
        dek = dec(kdf(norm_rk(j.get("recovery_key", "")), L["salt_rk"]), L["dek_rk"])
    except Exception:
        audit("恢复密钥错误", f"ledger={lid}")
        abort(403, "恢复密钥错误")
    s1, s2 = os.urandom(16), os.urandom(16)
    rk = new_recovery_key()
    x("update ledger set salt=?,dek_pw=?,salt_rk=?,dek_rk=? where id=?",
      (s1, enc(kdf(new_pw, s1), dek), s2, enc(kdf(norm_rk(rk), s2), dek), lid))
    KEYS[lid] = (dek, time.time())
    audit("恢复密钥重置密码", f"ledger={lid}")
    return jsonify(recovery_key=rk)


@app.post("/api/ledgers/<int:lid>/change_password")
def api_change_pw(lid):
    L = get_ledger(lid)
    j = request.json or {}
    try:
        dek = dec(kdf(j.get("old_password", ""), L["salt"]), L["dek_pw"])
    except Exception:
        abort(403, "原密码错误")
    if len(j.get("new_password", "")) < 6:
        abort(400, "新密码至少 6 位")
    s1 = os.urandom(16)
    x("update ledger set salt=?,dek_pw=? where id=?", (s1, enc(kdf(j["new_password"], s1), dek), lid))
    audit("修改密码", f"ledger={lid}")
    return jsonify(ok=True)


# ---------------- API: 字段 ----------------
@app.get("/api/ledgers/<int:lid>/fields")
def api_fields(lid):
    get_ledger(lid)
    return jsonify([dict(r) for r in q("select * from field_def where ledger_id=? order by order_no,id", (lid,))])


@app.post("/api/ledgers/<int:lid>/fields")
def api_add_field(lid):
    get_ledger(lid)
    j = request.json or {}
    label = (j.get("label") or "").strip()
    if not label:
        abort(400, "字段名不能为空")
    key = "f_" + uuid.uuid4().hex[:8]
    o = q("select max(order_no) m from field_def where ledger_id=?", (lid,), one=True)["m"] or 0
    x("insert into field_def(ledger_id,key,label,type,options,required,order_no) values(?,?,?,?,?,?,?)",
      (lid, key, label, j.get("type", "text"), j.get("options", ""), int(j.get("required", 0)), o + 1))
    return jsonify(key=key)


@app.put("/api/fields/<int:fid>")
def api_edit_field(fid):
    j = request.json or {}
    f = q("select * from field_def where id=?", (fid,), one=True) or abort(404)
    x("update field_def set label=?,type=?,options=?,required=?,order_no=? where id=?",
      (j.get("label", f["label"]), f["type"] if f["is_core"] else j.get("type", f["type"]),
       j.get("options", f["options"]), j.get("required", f["required"]) if not f["is_core"] else f["required"],
       j.get("order_no", f["order_no"]), fid))
    return jsonify(ok=True)


@app.delete("/api/fields/<int:fid>")
def api_del_field(fid):
    f = q("select * from field_def where id=?", (fid,), one=True) or abort(404)
    if f["is_core"]:
        abort(400, "核心字段不可删除")
    x("delete from field_def where id=?", (fid,))
    return jsonify(ok=True)


# ---------------- API: 记录 ----------------
@app.get("/api/ledgers/<int:lid>/records")
def api_records(lid):
    key = dek_of(lid)
    kw = (request.args.get("q") or "").strip()
    rows = [rec_dict(r, key) for r in q("select * from record where ledger_id=? order by seq desc", (lid,))]
    if kw:
        rows = [r for r in rows if kw in json.dumps(r["data"], ensure_ascii=False)]
    return jsonify(rows)


def validate(lid, d):
    L = get_ledger(lid)
    for f in q("select * from field_def where ledger_id=?", (lid,)):
        if f["required"] and not str(d.get(f["key"], "")).strip():
            abort(400, f"「{f['label']}」为必填项")
    if L["kind"] == "secret" and d.get("secret_level") not in LEVELS:
        abort(400, "请选择密级(内部/秘密/机密)")


@app.post("/api/ledgers/<int:lid>/records")
def api_add_record(lid):
    dek_of(lid)
    d = (request.json or {}).get("data", {})
    validate(lid, d)
    rid = x("insert into record(ledger_id,seq,data,created_at) values(?,?,?,?)",
            (lid, next_seq(lid), pack(lid, d), datetime.now().strftime("%F %T")))
    audit("新增记录", f"ledger={lid} id={rid}")
    return jsonify(id=rid)


@app.put("/api/records/<int:rid>")
def api_edit_record(rid):
    r = q("select * from record where id=?", (rid,), one=True) or abort(404)
    dek_of(r["ledger_id"])
    d = (request.json or {}).get("data", {})
    validate(r["ledger_id"], d)
    x("update record set data=? where id=?", (pack(r["ledger_id"], d), rid))
    audit("修改记录", f"id={rid}")
    return jsonify(ok=True)


@app.delete("/api/records/<int:rid>")
def api_del_record(rid):
    r = q("select * from record where id=?", (rid,), one=True) or abort(404)
    dek_of(r["ledger_id"])
    for a in q("select * from attachment where record_id=?", (rid,)):
        _rm(a["store"])
    x("delete from attachment where record_id=?", (rid,))
    x("delete from record where id=?", (rid,))
    audit("删除记录", f"id={rid}")
    return jsonify(ok=True)


def _rm(store):
    try:
        os.remove(os.path.join(FILES, store))
    except OSError:
        pass


# ---------------- API: 附件 + 自动识别 ----------------
def save_attachment(rid, typ, fname, blob):
    r = q("select * from record where id=?", (rid,), one=True) or abort(404)
    key = dek_of(r["ledger_id"])
    store = uuid.uuid4().hex  # 磁盘文件名随机,不泄露原名
    with open(os.path.join(FILES, store), "wb") as f:
        f.write(enc(key, blob) if key else blob)
    name = fname if not key else "E:" + base64.b64encode(enc(key, fname.encode())).decode()
    return x("insert into attachment(record_id,type,store,name,sha256,size,created_at) values(?,?,?,?,?,?,?)",
             (rid, typ, store, name, hashlib.sha256(blob).hexdigest(), len(blob),
              datetime.now().strftime("%F %T")))


@app.post("/api/records/<int:rid>/attachments")
def api_upload(rid):
    typ = request.form.get("type", "electronic")
    ids = [save_attachment(rid, typ, f.filename, f.read()) for f in request.files.getlist("file")]
    audit("上传附件", f"record={rid} n={len(ids)}")
    return jsonify(ids=ids)


@app.get("/api/attachments/<int:aid>")
def api_download(aid):
    a = q("select * from attachment where id=?", (aid,), one=True) or abort(404)
    r = q("select * from record where id=?", (a["record_id"],), one=True)
    key = dek_of(r["ledger_id"])
    with open(os.path.join(FILES, a["store"]), "rb") as f:
        blob = f.read()
    if key:
        blob = dec(key, blob)
        audit("下载密件附件", f"att={aid}")
    return send_file(io.BytesIO(blob), download_name=_aname(a, key), as_attachment=True)


@app.delete("/api/attachments/<int:aid>")
def api_del_att(aid):
    a = q("select * from attachment where id=?", (aid,), one=True) or abort(404)
    r = q("select * from record where id=?", (a["record_id"],), one=True)
    dek_of(r["ledger_id"])
    _rm(a["store"])
    x("delete from attachment where id=?", (aid,))
    return jsonify(ok=True)


DOCNO_RE = re.compile(r"[\u4e00-\u9fa5A-Za-z0-9]{1,16}[〔\[\(（]\s*\d{4}\s*[〕\]\)）]\s*\d{1,5}\s*号")
DATE_RE = re.compile(r"(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})")


def extract_text(fname, blob):
    ext = fname.lower().rsplit(".", 1)[-1] if "." in fname else ""
    try:
        if ext == "pdf":
            from pypdf import PdfReader
            rd = PdfReader(io.BytesIO(blob))
            return "\n".join((p.extract_text() or "") for p in rd.pages[:2]), "pdf"
        if ext == "docx":
            d = Document(io.BytesIO(blob))
            return "\n".join(p.text for p in d.paragraphs[:60]), "docx"
        if ext in ("txt", "md"):
            for enc_ in ("utf-8", "gbk"):
                try:
                    return blob.decode(enc_), "txt"
                except UnicodeDecodeError:
                    pass
        if ext in ("png", "jpg", "jpeg", "bmp", "tif", "tiff"):
            try:
                import pytesseract
                from PIL import Image
                return pytesseract.image_to_string(Image.open(io.BytesIO(blob)), lang="chi_sim"), "ocr"
            except Exception:
                return "", "ocr_unavailable"
    except Exception:
        pass
    return "", "none"


def recognize(fname, blob):
    text, how = extract_text(fname, blob)
    base = fname.rsplit(".", 1)[0]
    res = {"how": how}
    m = DOCNO_RE.search(text) or DOCNO_RE.search(base)
    if m:
        res["doc_no"] = re.sub(r"\s+", "", m.group(0))
    m = DATE_RE.search(text)
    if m:
        res["doc_date"] = "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    for lv in ("机密", "秘密", "内部"):
        if re.search(lv + r"\s*[★☆]?\s*(\d+\s*[年个月])?", text[:300]) and lv in text[:300]:
            res["secret_level"] = lv
            break
    title = None
    if "_" in base or "-" in base:  # 文件名规则: 文号_标题
        parts = re.split(r"[_\-]", base, 1)
        if res.get("doc_no") and res["doc_no"] in parts[0].replace(" ", ""):
            title = parts[1]
    if not title:
        for line in [l.strip() for l in text.splitlines() if l.strip()][:15]:
            if 6 <= len(line) <= 60 and not DOCNO_RE.search(line) and not DATE_RE.search(line) \
                    and line not in ("机密", "秘密", "内部"):
                title = line
                break
    res["title"] = title or base
    return res


@app.post("/api/recognize")
def api_recognize():
    f = request.files["file"]
    return jsonify(recognize(f.filename, f.read()))


@app.post("/api/ledgers/<int:lid>/auto_match")
def api_auto_match(lid):
    """批量拖入文件:按文号(文件名或内容)匹配本台账记录,自动挂接;其余返回待确认。"""
    key = dek_of(lid)
    typ = request.form.get("type", "scan")
    recs = {}
    for r in q("select * from record where ledger_id=?", (lid,)):
        recs[r["id"]] = unpack(lid, r["data"], key)
    matched, pending = [], []
    for f in request.files.getlist("file"):
        blob = f.read()
        info = recognize(f.filename, blob)
        hit = None
        if info.get("doc_no"):
            hit = next((i for i, d in recs.items()
                        if re.sub(r"\s+", "", d.get("doc_no", "")) == info["doc_no"]), None)
        if not hit:  # 文件名包含标题
            b = f.filename.rsplit(".", 1)[0]
            hit = next((i for i, d in recs.items() if d.get("title") and d["title"] in b), None)
        if hit:
            if q("select 1 from attachment where record_id=? and sha256=?",
                 (hit, hashlib.sha256(blob).hexdigest()), one=True):
                pending.append({"name": f.filename, "reason": "重复文件,已跳过"})
                continue
            save_attachment(hit, typ, f.filename, blob)
            matched.append({"name": f.filename, "record_id": hit, "doc_no": recs[hit].get("doc_no")})
        else:
            pending.append({"name": f.filename, "reason": "未找到匹配记录", "guess": info})
    return jsonify(matched=matched, pending=pending)


# ---------------- API: Excel ----------------
@app.post("/api/ledgers/<int:lid>/import_preview")
def api_import_preview(lid):
    dek_of(lid)
    wb = openpyxl.load_workbook(io.BytesIO(request.files["file"].read()), data_only=True)
    ws = wb.active
    rows = [[("" if c is None else str(c)) for c in r] for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        abort(400, "Excel 为空")
    headers = rows[0]
    fields = [dict(r) for r in q("select * from field_def where ledger_id=?", (lid,))]
    mapping = {}
    for i, h in enumerate(headers):
        f = next((f for f in fields if f["label"] == h.strip()), None)
        mapping[i] = f["key"] if f else None
    return jsonify(headers=headers, mapping=mapping, preview=rows[1:6], total=len(rows) - 1)


@app.post("/api/ledgers/<int:lid>/import")
def api_import(lid):
    """mapping: {列序号: 字段key | "__new__" | null}; 列名即新字段名。"""
    dek_of(lid)
    mapping = json.loads(request.form["mapping"])
    wb = openpyxl.load_workbook(io.BytesIO(request.files["file"].read()), data_only=True)
    rows = [[("" if c is None else (c.strftime("%F") if hasattr(c, "strftime") else str(c))) for c in r]
            for r in wb.active.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c.strip() for c in r)]
    headers = rows[0]
    o = q("select max(order_no) m from field_def where ledger_id=?", (lid,), one=True)["m"] or 0
    cols = {}
    for i, m in mapping.items():
        i = int(i)
        if m == "__new__":
            o += 1
            key = "f_" + uuid.uuid4().hex[:8]
            x("insert into field_def(ledger_id,key,label,type,order_no) values(?,?,?,?,?)",
              (lid, key, headers[i].strip() or f"列{i + 1}", "text", o))
            cols[i] = key
        elif m:
            cols[i] = m
    L = get_ledger(lid)
    exist = {re.sub(r"\s+", "", unpack(lid, r["data"], dek_of(lid)).get("doc_no", ""))
             for r in q("select * from record where ledger_id=?", (lid,))}
    ok = skip = 0
    errs = []
    for n, r in enumerate(rows[1:], start=2):
        d = {k: (r[i] if i < len(r) else "") for i, k in cols.items()}
        no = re.sub(r"\s+", "", d.get("doc_no", ""))
        if no and no in exist:
            skip += 1
            continue
        try:
            if L["kind"] == "secret" and d.get("secret_level") not in LEVELS:
                raise ValueError("密级无效:" + str(d.get("secret_level")))
            if not (d.get("title") or d.get("doc_no")):
                raise ValueError("文号和标题均为空")
            x("insert into record(ledger_id,seq,data,created_at) values(?,?,?,?)",
              (lid, next_seq(lid), pack(lid, d), datetime.now().strftime("%F %T")))
            exist.add(no)
            ok += 1
        except Exception as e:
            errs.append(f"第{n}行: {e}")
    audit("导入Excel", f"ledger={lid} ok={ok} skip={skip} err={len(errs)}")
    return jsonify(ok=ok, skipped=skip, errors=errs)


@app.get("/api/ledgers/<int:lid>/export")
def api_export(lid):
    key = dek_of(lid)
    fields = q("select * from field_def where ledger_id=? order by order_no,id", (lid,))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["序号"] + [f["label"] for f in fields])
    for r in reversed(q("select * from record where ledger_id=? order by seq desc", (lid,))):
        d = unpack(lid, r["data"], key)
        ws.append([r["seq"]] + [d.get(f["key"], "") for f in fields])
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    audit("导出台账", f"ledger={lid}")
    return send_file(b, download_name="台账导出.xlsx", as_attachment=True)


# ---------------- API: 流转单 / 传阅清单 ----------------
def cn_font(doc, size=10.5):
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(size)
    st.element.rPr.rFonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", "宋体")


def title_p(doc, text, size=18):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)


def set_cell(c, text, bold=False):
    c.text = ""
    r = c.paragraphs[0].add_run(str(text))
    r.bold = bold


def send_doc(doc, name):
    b = io.BytesIO()
    doc.save(b)
    b.seek(0)
    return send_file(b, download_name=name, as_attachment=True)


def get_orgs():
    return {"leaders": [r["name"] for r in q("select name from org_item where kind='leader' order by order_no,id")],
            "depts": [r["name"] for r in q("select name from org_item where kind='dept' order by order_no,id")]}


@app.get("/api/org")
def api_org_get():
    return jsonify(get_orgs())


@app.put("/api/org")
def api_org_put():
    j = request.json or {}
    clean = lambda a: [n.strip() for n in a if n and n.strip() and n.strip() != sheetmod.ALL_DEPTS]
    lead, dept = clean(j.get("leaders", [])), clean(j.get("depts", []))
    with _lock, db() as c:
        c.execute("delete from org_item")
        for kind, names in (("leader", lead), ("dept", dept)):
            seen = set()
            for n in names:
                if n not in seen:
                    seen.add(n)
                    c.execute("insert into org_item(kind,name,order_no) values(?,?,?)", (kind, n, len(seen)))
    audit("修改领导/部门清单")
    return jsonify(get_orgs())


def template_path():
    for p in (os.path.join(APPDIR, "templates", "承办单.docx"), os.path.join(BASE, "templates", "承办单.docx")):
        if os.path.exists(p):
            return p
    abort(400, "缺少承办单模板")


SHEET_KEYS = ("unit", "doc_date", "doc_no", "secret_level", "pages", "title")


def _flow_of(d):
    f = d.get("_flow") or {}
    return {"leaders": f.get("leaders", []), "depts": f.get("depts", []), "all_depts": bool(f.get("all_depts"))}


@app.post("/api/ledgers/<int:lid>/sheets")
def api_sheets(lid):
    """生成承办单(可多份)。items: [{record_id?, data?, flow?}];override_flow 统一覆盖;save=true 同步写入台账。
    返回 docx;响应头 X-Record-Ids 为涉及的记录 id。"""
    dek_of(lid)
    j = request.json or {}
    items, save = j.get("items") or [], bool(j.get("save"))
    ov = j.get("override_flow")
    if not items:
        abort(400, "未选择文件")
    out, ids = [], []
    for it in items:
        rid = it.get("record_id")
        if rid:
            r = q("select * from record where id=? and ledger_id=?", (rid, lid), one=True) or abort(400, "记录不属于该台账")
            d = unpack(lid, r["data"], dek_of(lid))
            d.update(it.get("data") or {})
        else:
            d = dict(it.get("data") or {})
        flow = ov if ov is not None else (it.get("flow") if it.get("flow") is not None else _flow_of(d))
        flow = {"leaders": flow.get("leaders", []), "depts": flow.get("depts", []),
                "all_depts": bool(flow.get("all_depts"))}
        if save:
            d["_flow"] = flow
            validate(lid, d)
            if rid:
                x("update record set data=? where id=?", (pack(lid, d), rid))
            else:
                rid = x("insert into record(ledger_id,seq,data,created_at) values(?,?,?,?)",
                        (lid, next_seq(lid), pack(lid, d), datetime.now().strftime("%F %T")))
        if rid:
            ids.append(rid)
        row = {k: d.get(k, "") for k in SHEET_KEYS}
        row.update(flow)
        out.append(row)
    blob = sheetmod.build_sheets(out, get_orgs(), template_path())
    audit("生成承办单", f"ledger={lid} n={len(out)} save={save}")
    resp = send_file(io.BytesIO(blob), download_name="文件承办单.docx", as_attachment=True)
    resp.headers["X-Record-Ids"] = ",".join(map(str, ids))
    resp.headers["Access-Control-Expose-Headers"] = "X-Record-Ids"
    return resp


@app.get("/api/records/<int:rid>/flow_sheet")
def api_flow(rid):
    r = q("select * from record where id=?", (rid,), one=True) or abort(404)
    lid = r["ledger_id"]
    d = unpack(lid, r["data"], dek_of(lid))
    row = {k: d.get(k, "") for k in SHEET_KEYS}
    row.update(_flow_of(d))
    blob = sheetmod.build_sheets([row], get_orgs(), template_path())
    audit("生成承办单", f"record={rid}")
    return send_file(io.BytesIO(blob), download_name="文件承办单.docx", as_attachment=True)


@app.post("/api/circulations")
def api_circ_create():
    j = request.json or {}
    lid = j.get("ledger_id")
    ids = j.get("record_ids") or []
    readers = [s.strip() for s in (j.get("readers") or []) if s.strip()]
    if not ids or not readers:
        abort(400, "请选择文件并填写受阅人")
    L = get_ledger(lid)
    key = dek_of(lid)
    recs = []
    for i in ids:
        r = q("select * from record where id=? and ledger_id=?", (i, lid), one=True) or abort(400, "记录不属于该台账")
        recs.append((r, unpack(lid, r["data"], key)))
    mx = ""
    if L["kind"] == "secret":
        mx = max((d.get("secret_level", "内部") for _, d in recs), key=LEVELS.index)
    no = "CY-%s-%03d" % (datetime.now().strftime("%Y%m%d"),
                         (q("select count(*) c from circulation", one=True)["c"] + 1))
    cid = x("insert into circulation(no,purpose,kind,max_level,readers,record_ids,created_at) values(?,?,?,?,?,?,?)",
            (no, j.get("purpose", ""), L["kind"], mx, json.dumps(readers, ensure_ascii=False),
             json.dumps(ids), datetime.now().strftime("%F %T")))
    # 回写台账的传阅记录(密件加密存放)
    for r, d in recs:
        d.setdefault("_circ", []).append({"no": no, "date": datetime.now().strftime("%F"), "readers": readers})
        x("update record set data=? where id=?", (pack(lid, d), r["id"]))
    audit("生成传阅清单", f"{no} n={len(ids)}")
    return jsonify(id=cid, no=no)


@app.get("/api/circulations")
def api_circ_list():
    return jsonify([{"id": c["id"], "no": c["no"], "kind": c["kind"], "max_level": c["max_level"],
                     "purpose": c["purpose"] if c["kind"] == "public" else "******",
                     "n": len(json.loads(c["record_ids"])), "created_at": c["created_at"]}
                    for c in q("select * from circulation order by id desc")])


@app.get("/api/circulations/<int:cid>/doc")
def api_circ_doc(cid):
    c = q("select * from circulation where id=?", (cid,), one=True) or abort(404)
    ids = json.loads(c["record_ids"])
    first = q("select * from record where id=?", (ids[0],), one=True)
    lid = first["ledger_id"]
    key = dek_of(lid)
    readers = json.loads(c["readers"])
    doc = Document()
    cn_font(doc, 10)
    s = doc.sections[0]
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = s.page_height, s.page_width
    s.left_margin = s.right_margin = Cm(1.8)
    if c["kind"] == "secret":
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run("%s ★" % c["max_level"]).bold = True
    title_p(doc, "文件传阅清单")
    doc.add_paragraph("清单编号:%s    传阅日期:%s    传阅事由:%s%s" % (
        c["no"], c["created_at"][:10], c["purpose"],
        ("    最高密级:" + c["max_level"]) if c["max_level"] else ""))
    t = doc.add_table(rows=1, cols=6)
    t.style = "Table Grid"
    for i, h in enumerate(["序号", "文号", "标题", "密级", "份号", "页数/备注"]):
        set_cell(t.rows[0].cells[i], h, True)
    for n, i in enumerate(ids, 1):
        r = q("select * from record where id=?", (i,), one=True)
        d = unpack(lid, r["data"], key)
        cs = t.add_row().cells
        for k, v in enumerate([n, d.get("doc_no", ""), d.get("title", ""), d.get("secret_level", "公开"),
                               d.get("copy_no", ""), ""]):
            set_cell(cs[k], v)
    doc.add_paragraph()
    doc.add_paragraph("签阅记录")
    t2 = doc.add_table(rows=1, cols=6)
    t2.style = "Table Grid"
    for i, h in enumerate(["序号", "受阅人", "收到时间", "阅毕时间", "签字", "备注"]):
        set_cell(t2.rows[0].cells[i], h, True)
    for n, nm in enumerate(readers, 1):
        cs = t2.add_row().cells
        set_cell(cs[0], n)
        set_cell(cs[1], nm)
    doc.add_paragraph("\n阅后请及时传递,不得擅自复制、摘抄。    制表人:__________    制表日期:%s" % c["created_at"][:10])
    audit("下载传阅清单", c["no"])
    return send_doc(doc, "传阅清单_%s.docx" % c["no"] if c["kind"] == "public" else "传阅清单.docx")


@app.get("/api/audit")
def api_audit():
    return jsonify([dict(r) for r in q("select * from audit order by id desc limit 200")])


init_db()
if __name__ == "__main__":
    port = int(os.environ.get("JY_PORT", 8765))
    print("机要文件管理工具(试用版) 已启动: http://127.0.0.1:%d  (关闭本窗口即退出)" % port)
    if FROZEN:
        threading.Timer(1.5, lambda: webbrowser.open("http://127.0.0.1:%d" % port)).start()
    app.run(host="127.0.0.1", port=port, debug=False)
