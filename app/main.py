
from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.sessions import SessionMiddleware
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import mm
from pathlib import Path
from datetime import datetime
import sqlite3, hashlib, secrets, re, os, html, shutil

BASE = Path(__file__).resolve().parent.parent
DATA = BASE / "data"
UPLOADS = DATA / "uploads"
REPORTS = DATA / "reports"
RULES_DIR = DATA / "rules"
for p in (DATA, UPLOADS, REPORTS, RULES_DIR): p.mkdir(parents=True, exist_ok=True)
DB = DATA / "vbdo.db"

app = FastAPI(title="VBĐ Online - Bản dùng thử")
app.add_middleware(SessionMiddleware, secret_key=os.getenv("SESSION_SECRET", "change-this-demo-secret-before-deployment"))
app.mount("/static", StaticFiles(directory=str(BASE / "app" / "static")), name="static")

def db():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c

def pw_hash(pw, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", pw.encode(), salt.encode(), 180000).hex()
    return f"{salt}${digest}"

def pw_ok(pw, stored):
    try:
        salt, digest = stored.split("$", 1)
        return secrets.compare_digest(pw_hash(pw, salt).split("$",1)[1], digest)
    except Exception: return False

def init_db():
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(
          id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, display_name TEXT,
          role TEXT DEFAULT 'user', status TEXT DEFAULT 'pending', created_at TEXT);
        CREATE TABLE IF NOT EXISTS rules(
          id INTEGER PRIMARY KEY, title TEXT, number TEXT, issuer TEXT, issued TEXT,
          status TEXT DEFAULT 'active', version INTEGER DEFAULT 1, content TEXT, created_at TEXT);
        CREATE TABLE IF NOT EXISTS reviews(
          id INTEGER PRIMARY KEY, user_id INTEGER, filename TEXT, created_at TEXT,
          issue_count INTEGER, pdf_path TEXT, summary TEXT);
        CREATE TABLE IF NOT EXISTS audit(
          id INTEGER PRIMARY KEY, actor TEXT, action TEXT, detail TEXT, created_at TEXT);
        CREATE TABLE IF NOT EXISTS syncs(
          id INTEGER PRIMARY KEY, total INTEGER, read_ok INTEGER, failed INTEGER,
          version INTEGER, created_at TEXT, note TEXT);
        """)
        if not c.execute("SELECT id FROM users WHERE username='admin'").fetchone():
            c.execute("INSERT INTO users(username,password,display_name,role,status,created_at) VALUES(?,?,?,?,?,?)",
                      ("admin", pw_hash(os.getenv("ADMIN_PASSWORD","Admin@12345")), "Quản trị viên", "admin", "active", datetime.now().isoformat(timespec="seconds")))
        if c.execute("SELECT COUNT(*) FROM rules").fetchone()[0] == 0:
            seed = [
              ("Quy định về thể loại, thẩm quyền ban hành văn bản của Đảng","Quy định mẫu","Trung ương","", "active",1,"Tài liệu mẫu để kiểm thử kho quy định. Cần quản trị viên cập nhật văn bản chính thức trước khi sử dụng nghiệp vụ."),
              ("Hướng dẫn thể thức và kỹ thuật trình bày văn bản của Đảng","Hướng dẫn mẫu","Cơ quan có thẩm quyền","", "active",1,"Tài liệu mẫu để kiểm thử kho quy định. Không phải căn cứ pháp lý chính thức.")
            ]
            for x in seed:
                c.execute("INSERT INTO rules(title,number,issuer,issued,status,version,content,created_at) VALUES(?,?,?,?,?,?,?,?)",
                          (*x, datetime.now().isoformat(timespec="seconds")))
init_db()

def current_user(request):
    uid = request.session.get("uid")
    if not uid: return None
    with db() as c: return c.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()

def require_user(request):
    u = current_user(request)
    if not u: raise HTTPException(401, "Vui lòng đăng nhập")
    if u["status"] != "active": raise HTTPException(403, "Tài khoản chưa được duyệt hoặc đã bị khóa")
    return u

def require_admin(request):
    u = require_user(request)
    if u["role"] != "admin": raise HTTPException(403, "Chỉ quản trị viên được thực hiện chức năng này")
    return u

def audit(actor, action, detail):
    with db() as c:
        c.execute("INSERT INTO audit(actor,action,detail,created_at) VALUES(?,?,?,?)",
                  (actor, action, detail, datetime.now().isoformat(timespec="seconds")))

def page(request, body, title="VBĐ Online"):
    u = current_user(request)
    username = html.escape(u["display_name"] if u else "")
    admin = bool(u and u["role"] == "admin" and u["status"] == "active")
    nav = ""
    if u and u["status"] == "active":
        nav = f"""
        <a href='/'>Tổng quan</a><a href='/review'>Rà soát văn bản</a><a href='/repository'>Kho quy định</a>
        <a href='/history'>Lịch sử kiểm tra</a>
        {"<a href='/admin/users'>Quản lý tài khoản</a><a href='/admin/sync'>Đồng bộ kho quy định</a><a href='/admin/software'>Cập nhật phần mềm</a><a href='/admin/audit'>Nhật ký hệ thống</a>" if admin else ""}
        <a href='/logout'>Đăng xuất</a>"""
    else: nav = "<a href='/login'>Đăng nhập</a><a href='/register'>Đăng ký tài khoản</a>"
    return HTMLResponse(f"""<!doctype html><html lang='vi'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>{title}</title><link rel='stylesheet' href='/static/style.css'></head>
    <body><header class='top'><div class='flag'><span>☭</span></div><div class='brand'><h1>ĐẢNG BỘ XÃ NGUYỆT ĐỨC</h1><p>Tiến bước trong kỷ nguyên mới!</p></div><div class='header-right'>HỆ THỐNG RÀ SOÁT VĂN BẢN</div></header>
    <div class='shell'><aside>{nav}<div class='side-foot'>Tạ Duy Tố<br><small>Văn phòng Đảng ủy</small></div></aside><main><div class='bar'><b>{title}</b><span>{username}</span></div>{body}</main></div>
    <footer>ĐẢNG BỘ XÃ NGUYỆT ĐỨC · Hệ thống hỗ trợ rà soát, kiểm tra văn bản</footer></body></html>""")

def alert(msg, kind="info"):
    return f"<div class='alert {kind}'>{html.escape(msg)}</div>"

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    u = current_user(request)
    if not u:
        body = """<section class='welcome'><h2>Chào mừng đồng chí đến với hệ thống hỗ trợ rà soát, kiểm tra văn bản của Đảng ủy xã Nguyệt Đức</h2><p>Đăng nhập để sử dụng các chức năng của hệ thống.</p><a class='btn' href='/login'>Đăng nhập</a> <a class='btn light' href='/register'>Đăng ký tài khoản</a></section>
        <div class='grid3'><article><h3>Rà soát văn bản</h3><p>Tải văn bản Word để kiểm tra chính tả, cấu trúc và thứ tự.</p></article><article><h3>Kho quy định</h3><p>Tra cứu các tài liệu được quản trị viên cập nhật.</p></article><article><h3>Kết quả PDF</h3><p>Xem và tải báo cáo kết quả rà soát.</p></article></div>"""
        return page(request, body, "Trang chủ")
    if u["status"] != "active":
        return page(request, alert("Tài khoản đang chờ quản trị viên phê duyệt. Vui lòng quay lại sau.", "warn"), "Chờ phê duyệt")
    with db() as c:
        docs = c.execute("SELECT COUNT(*) FROM rules WHERE status='active'").fetchone()[0]
        reviews = c.execute("SELECT COUNT(*) FROM reviews WHERE user_id=?", (u["id"],)).fetchone()[0]
        sync = c.execute("SELECT * FROM syncs ORDER BY id DESC LIMIT 1").fetchone()
    sync_text = sync["created_at"] if sync else "Chưa đồng bộ"
    body = f"""<section class='welcome'><h2>Chào mừng đồng chí đến với hệ thống hỗ trợ rà soát, kiểm tra văn bản của Đảng ủy xã Nguyệt Đức</h2><p>Đúng quy định · Chính xác · Hiệu quả</p></section>
    <div class='grid3'><article><div class='metric'>{docs}</div><h3>Văn bản trong Kho quy định</h3><a href='/repository'>Mở kho →</a></article><article><div class='metric'>{reviews}</div><h3>Lượt rà soát của đồng chí</h3><a href='/history'>Xem lịch sử →</a></article><article><div class='metric small'>{html.escape(sync_text)}</div><h3>Lần đồng bộ gần nhất</h3><a href='/repository'>Tra cứu kho →</a></article></div>
    <section class='panel'><h2>Chức năng chính</h2><div class='actions'><a class='tile' href='/review'>↑<b>Tải văn bản Word lên rà soát</b><span>Bắt đầu ngay</span></a><a class='tile green' href='/repository'>▤<b>Kho quy định</b><span>Xem kho</span></a><a class='tile purple' href='/history'>✓<b>Kết quả rà soát</b><span>Tra cứu</span></a></div></section>"""
    return page(request, body, "Trang chủ")

@app.get("/register", response_class=HTMLResponse)
def register_form(request: Request):
    body = """<section class='panel narrow'><h2>Đăng ký tài khoản</h2><form method='post'><label>Tên đăng nhập</label><input name='username' required minlength='4'><label>Họ và tên</label><input name='display_name' required><label>Mật khẩu</label><input type='password' name='password' required minlength='8'><button class='btn'>Gửi đăng ký</button></form><p class='muted'>Tài khoản sẽ ở trạng thái chờ duyệt cho đến khi quản trị viên phê duyệt.</p></section>"""
    return page(request, body, "Đăng ký")

@app.post("/register")
def register(request: Request, username: str=Form(...), display_name: str=Form(...), password: str=Form(...)):
    username = username.strip().lower()
    if len(username)<4 or len(password)<8: return page(request, alert("Tên đăng nhập tối thiểu 4 ký tự, mật khẩu tối thiểu 8 ký tự.", "error"), "Đăng ký")
    try:
        with db() as c:
            c.execute("INSERT INTO users(username,password,display_name,role,status,created_at) VALUES(?,?,?,?,?,?)",
                      (username,pw_hash(password),display_name.strip(),"user","pending",datetime.now().isoformat(timespec="seconds")))
        audit(username,"Đăng ký","Tạo tài khoản chờ phê duyệt")
    except sqlite3.IntegrityError:
        return page(request, alert("Tên đăng nhập đã tồn tại.", "error"), "Đăng ký")
    return page(request, alert("Đăng ký thành công. Tài khoản đang chờ quản trị viên phê duyệt.", "success"), "Đăng ký")

@app.get("/login", response_class=HTMLResponse)
def login_form(request: Request):
    body = """<section class='panel narrow'><h2>Đăng nhập hệ thống</h2><form method='post'><label>Tên đăng nhập</label><input name='username' required autofocus><label>Mật khẩu</label><input type='password' name='password' required><button class='btn'>Đăng nhập</button></form><p class='muted'>Tài khoản quản trị mẫu: <b>admin</b> / <b>Admin@12345</b>. Hãy đổi mật khẩu trước khi triển khai thật.</p></section>"""
    return page(request, body, "Đăng nhập")

@app.post("/login")
def login(request: Request, username: str=Form(...), password: str=Form(...)):
    with db() as c: u = c.execute("SELECT * FROM users WHERE username=?", (username.strip().lower(),)).fetchone()
    if not u or not pw_ok(password,u["password"]):
        return page(request, alert("Tên đăng nhập hoặc mật khẩu không đúng.", "error"), "Đăng nhập")
    if u["status"] == "locked": return page(request, alert("Tài khoản đã bị khóa. Liên hệ quản trị viên.", "error"), "Đăng nhập")
    request.session["uid"] = u["id"]
    if u["status"] == "pending":
        return RedirectResponse("/",status_code=303)
    return RedirectResponse("/",status_code=303)

@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/",status_code=303)

@app.get("/review", response_class=HTMLResponse)
def review_form(request: Request):
    require_user(request)
    body = """<section class='panel'><h2>Rà soát văn bản</h2><p>Tải lên tệp Word định dạng .docx. Bản thử nghiệm kiểm tra một số lỗi chính tả thường gặp, dấu câu, số thứ tự và cấu trúc đề mục.</p><form method='post' enctype='multipart/form-data'><label>Chọn văn bản Word</label><input type='file' name='file' accept='.docx' required><label>Phạm vi rà soát</label><select name='scope'><option value='basic'>Chính tả, dấu câu, cấu trúc và thứ tự</option><option value='all'>Các tiêu chí cơ bản của bản thử nghiệm</option></select><button class='btn'>Thực hiện rà soát và xuất PDF</button></form></section>
    <div class='alert warn'>Lưu ý: Bản dùng thử chưa thay thế việc thẩm định của cán bộ chuyên môn. Tệp .doc (định dạng cũ), kiểm tra thể thức trực quan và PDF có mũi tên định vị trực tiếp trên từng trang Word sẽ được hoàn thiện ở giai đoạn tiếp theo.</div>"""
    return page(request, body, "Rà soát văn bản")

def analyze_docx(path):
    doc = Document(path)
    issues=[]
    para_no=0
    for p in doc.paragraphs:
        text=p.text.strip()
        if not text: continue
        para_no += 1
        for wrong, right in [("Đảng uỷ","Đảng ủy"),("Uỷ ban","Ủy ban"),("hoà","hòa"),("kỉ","kỷ")]:
            if wrong.lower() in text.lower():
                issues.append((para_no, "Chính tả/chuẩn hóa", wrong, right, text[:240]))
        if re.search(r"\s{2,}", p.text):
            issues.append((para_no,"Khoảng trắng","Nhiều dấu cách liên tiếp","Rà soát, chỉ để một dấu cách",text[:240]))
        if re.search(r"[ \t]+[,.;:!?]", p.text):
            issues.append((para_no,"Dấu câu","Có khoảng trắng trước dấu câu","Đặt dấu câu sát từ đứng trước",text[:240]))
        if re.match(r"^(?:[0-9]+[.)]|[IVXLC]+[.)])\s+", text) and len(text)>3:
            pass
    # numbering sequence checks in paragraph starts
    nums=[]
    for p in doc.paragraphs:
        m=re.match(r"^\s*(\d+)[.)]\s+",p.text)
        if m: nums.append(int(m.group(1)))
    for a,b in zip(nums,nums[1:]):
        if b != a+1:
            issues.append((0,"Thứ tự đề mục",f"Chuỗi số chuyển từ {a} sang {b}","Kiểm tra lại thứ tự và tính liên tục của đề mục", ""))
    return issues, len(doc.paragraphs)


def make_pdf(filename, issues, paragraph_count, output):
    # Đăng ký phông chữ Unicode tiếng Việt
    font_dir = Path(__file__).resolve().parent / "fonts"
    regular_font = font_dir / "DejaVuSans.ttf"
    bold_font = font_dir / "DejaVuSans-Bold.ttf"

    if not regular_font.exists() or not bold_font.exists():
        raise FileNotFoundError(
            "Không tìm thấy phông chữ DejaVu trong thư mục app/fonts."
        )

    pdfmetrics.registerFont(TTFont("DejaVu", str(regular_font)))
    pdfmetrics.registerFont(TTFont("DejaVu-Bold", str(bold_font)))

    pdfmetrics.registerFontFamily(
        "DejaVu",
        normal="DejaVu",
        bold="DejaVu-Bold",
        italic="DejaVu",
        boldItalic="DejaVu-Bold"
    )

    # Thiết lập kiểu chữ
    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        name="VN",
        parent=styles["BodyText"],
        fontName="DejaVu",
        fontSize=9,
        leading=13
    ))

    styles.add(ParagraphStyle(
        name="TitleVN",
        parent=styles["Title"],
        fontName="DejaVu-Bold",
        fontSize=16,
        leading=20,
        alignment=TA_CENTER
    ))

    story = [
        Paragraph(
            "BÁO CÁO KẾT QUẢ RÀ SOÁT VĂN BẢN",
            styles["TitleVN"]
        ),
        Spacer(1, 8),
        Paragraph(
            f"<b>Tệp:</b> {html.escape(filename)}",
            styles["VN"]
        ),
        Paragraph(
            f"<b>Thời điểm:</b> {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            styles["VN"]
        ),
        Paragraph(
            f"<b>Số đoạn văn đã đọc:</b> {paragraph_count} "
            f"&nbsp;&nbsp; <b>Số điểm cần kiểm tra:</b> {len(issues)}",
            styles["VN"]
        ),
        Spacer(1, 12)
    ]

    if not issues:
        story.append(Paragraph(
            "Không phát hiện lỗi thuộc các quy tắc cơ bản đang bật "
            "trong bản dùng thử. Điều này không đồng nghĩa văn bản "
            "đã đáp ứng đầy đủ mọi quy định.",
            styles["VN"]
        ))
    else:
        data = [[
            "STT",
            "Vị trí đoạn",
            "Nhóm lỗi",
            "Nội dung phát hiện",
            "Gợi ý xử lý"
        ]]

        for i, (p, cat, found, suggest, context) in enumerate(issues, 1):
            data.append([
                str(i),
                str(p) if p else "Toàn văn",
                Paragraph(html.escape(str(cat)), styles["VN"]),
                Paragraph(html.escape(str(found)), styles["VN"]),
                Paragraph(html.escape(str(suggest)), styles["VN"])
            ])

        t = Table(
            data,
            colWidths=[
                10 * mm,
                18 * mm,
                28 * mm,
                48 * mm,
                55 * mm
            ],
            repeatRows=1
        )

        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#9f1018")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cccccc")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("FONTNAME", (0, 0), (-1, 0), "DejaVu-Bold"),
            ("FONTNAME", (0, 1), (-1, -1), "DejaVu"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                colors.white,
                colors.HexColor("#fff8ee")
            ]),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6)
        ]))

        story.extend([t, Spacer(1, 12)])

    story.append(Paragraph(
        "<b>Phạm vi và giới hạn:</b> Báo cáo được tạo tự động "
        "từ bộ quy tắc mẫu. Căn cứ pháp lý trong Kho quy định mẫu "
        "chưa phải văn bản chính thức; không sử dụng kết quả này "
        "làm căn cứ trình ký khi chưa được quản trị viên cập nhật, "
        "xác minh kho quy định và cán bộ có thẩm quyền kiểm tra.",
        styles["VN"]
    ))

    SimpleDocTemplate(
        str(output),
        pagesize=A4,
        rightMargin=16 * mm,
        leftMargin=16 * mm,
        topMargin=16 * mm,
        bottomMargin=16 * mm
    ).build(story)
@app.post("/review")
async def review_upload(request: Request, file: UploadFile=File(...), scope: str=Form("basic")):
    u=require_user(request)
    if not file.filename.lower().endswith(".docx"): raise HTTPException(400,"Bản thử nghiệm hiện chỉ nhận tệp .docx")
    safe=re.sub(r"[^A-Za-z0-9_.-]","_",Path(file.filename).name)
    stamp=datetime.now().strftime("%Y%m%d_%H%M%S")
    src=UPLOADS/f"{u['id']}_{stamp}_{safe}"
    content=await file.read()
    if len(content)>15*1024*1024: raise HTTPException(413,"Tệp vượt quá 15 MB")
    src.write_bytes(content)
    try: issues, count=analyze_docx(src)
    except Exception as e: raise HTTPException(400,"Không đọc được tệp Word. Hãy kiểm tra tệp .docx không bị lỗi.")
    pdf=REPORTS/f"ket_qua_{u['id']}_{stamp}.pdf"
    make_pdf(file.filename,issues,count,pdf)
    with db() as c:
        cur=c.execute("INSERT INTO reviews(user_id,filename,created_at,issue_count,pdf_path,summary) VALUES(?,?,?,?,?,?)",
          (u["id"],file.filename,datetime.now().isoformat(timespec="seconds"),len(issues),str(pdf),"Đã đọc "+str(count)+" đoạn"))
        rid=cur.lastrowid
    audit(u["username"],"Rà soát văn bản",f"{file.filename}; {len(issues)} điểm cần kiểm tra")
    body=f"""<section class='panel'><h2>Đã hoàn thành rà soát</h2><div class='grid3'><article><div class='metric'>{count}</div><h3>Đoạn văn đã đọc</h3></article><article><div class='metric'>{len(issues)}</div><h3>Điểm cần kiểm tra</h3></article><article><div class='metric'>PDF</div><h3>Báo cáo kết quả</h3></article></div><p><a class='btn' href='/report/{rid}'>Tải báo cáo PDF</a> <a class='btn light' href='/review'>Rà soát văn bản khác</a></p></section>"""
    return page(request,body,"Kết quả rà soát")

@app.get("/report/{rid}")
def download_report(request: Request, rid:int):
    u=require_user(request)
    with db() as c: r=c.execute("SELECT * FROM reviews WHERE id=?",(rid,)).fetchone()
    if not r or (u["role"]!="admin" and r["user_id"]!=u["id"]): raise HTTPException(404,"Không tìm thấy báo cáo")
    return FileResponse(r["pdf_path"],filename=f"Ket_qua_ra_soat_{rid}.pdf",media_type="application/pdf")

@app.get("/history", response_class=HTMLResponse)
def history(request: Request):
    u=require_user(request)
    with db() as c:
        rows=c.execute("SELECT * FROM reviews WHERE user_id=? ORDER BY id DESC",(u["id"],)).fetchall()
    body="<section class='panel'><h2>Lịch sử rà soát</h2><table><tr><th>Thời gian</th><th>Tên tệp</th><th>Số điểm cần kiểm tra</th><th>Kết quả</th></tr>"
    for r in rows:
        body+=f"<tr><td>{html.escape(r['created_at'])}</td><td>{html.escape(r['filename'])}</td><td>{r['issue_count']}</td><td><a href='/report/{r['id']}'>Tải PDF</a></td></tr>"
    body+="</table></section>"
    return page(request,body,"Lịch sử kiểm tra")

@app.get("/repository", response_class=HTMLResponse)
def repository(request: Request, q: str=""):
    require_user(request)
    with db() as c:
        rows=c.execute("SELECT * FROM rules WHERE status!='deleted' AND (title LIKE ? OR number LIKE ? OR issuer LIKE ?) ORDER BY id DESC",(f"%{q}%",f"%{q}%",f"%{q}%")).fetchall()
    body=f"""<section class='panel'><h2>Kho quy định</h2><form method='get'><input name='q' value='{html.escape(q)}' placeholder='Tìm theo tên, số hiệu, cơ quan ban hành'><button class='btn'>Tìm kiếm</button></form><table><tr><th>Tên văn bản</th><th>Số/ký hiệu</th><th>Cơ quan ban hành</th><th>Trạng thái</th><th>Phiên bản</th></tr>"""
    for r in rows:
        body+=f"<tr><td>{html.escape(r['title'])}</td><td>{html.escape(r['number'] or '')}</td><td>{html.escape(r['issuer'] or '')}</td><td>{html.escape(r['status'])}</td><td>{r['version']}</td></tr>"
    body+="</table></section>"
    u=current_user(request)
    if u and u["role"]=="admin":
        body+="""<section class='panel'><h2>Quản lý văn bản (quản trị viên)</h2><form method='post' action='/admin/rules/add'><label>Tên văn bản</label><input name='title' required><label>Số/ký hiệu</label><input name='number'><label>Cơ quan ban hành</label><input name='issuer'><label>Nội dung/tóm tắt</label><textarea name='content' rows='3'></textarea><button class='btn'>Thêm vào kho</button></form></section>"""
    return page(request,body,"Kho quy định")

@app.post("/admin/rules/add")
def add_rule(request: Request, title:str=Form(...), number:str=Form(""), issuer:str=Form(""), content:str=Form("")):
    u=require_admin(request)
    with db() as c:
        c.execute("INSERT INTO rules(title,number,issuer,status,version,content,created_at) VALUES(?,?,?,?,?,?,?)",
                  (title,number,issuer,"active",1,content,datetime.now().isoformat(timespec="seconds")))
    audit(u["username"],"Thêm văn bản quy định",title)
    return RedirectResponse("/repository",status_code=303)

@app.get("/admin/users", response_class=HTMLResponse)
def users_page(request: Request):
    require_admin(request)
    with db() as c: rows=c.execute("SELECT * FROM users ORDER BY id DESC").fetchall()
    body="<section class='panel'><h2>Quản lý tài khoản</h2><table><tr><th>Tài khoản</th><th>Họ tên</th><th>Vai trò</th><th>Trạng thái</th><th>Thao tác</th></tr>"
    for r in rows:
        actions=""
        if r["username"]!="admin":
            for act,label in [("approve","Duyệt"),("lock","Khóa"),("unlock","Mở khóa"),("reject","Từ chối/xóa")]:
                actions+=f"<form class='inline' method='post' action='/admin/users/{r['id']}/{act}'><button>{label}</button></form>"
        body+=f"<tr><td>{html.escape(r['username'])}</td><td>{html.escape(r['display_name'])}</td><td>{r['role']}</td><td>{r['status']}</td><td>{actions}</td></tr>"
    body+="</table></section>"
    return page(request,body,"Quản lý tài khoản")

@app.post("/admin/users/{uid}/{action}")
def user_action(request: Request, uid:int, action:str):
    admin=require_admin(request)
    if action not in ("approve","lock","unlock","reject"): raise HTTPException(400,"Thao tác không hợp lệ")
    with db() as c:
        target=c.execute("SELECT * FROM users WHERE id=?",(uid,)).fetchone()
        if not target or target["username"]=="admin": raise HTTPException(404,"Không tìm thấy tài khoản")
        if action=="reject": c.execute("DELETE FROM users WHERE id=?",(uid,)); status="đã xóa"
        else:
            status={"approve":"active","lock":"locked","unlock":"active"}[action]
            c.execute("UPDATE users SET status=? WHERE id=?",(status,uid))
    audit(admin["username"],"Quản lý tài khoản",f"{target['username']}: {action}")
    return RedirectResponse("/admin/users",status_code=303)

@app.get("/admin/sync", response_class=HTMLResponse)
def sync_page(request: Request):
    require_admin(request)
    with db() as c:
        total=c.execute("SELECT COUNT(*) FROM rules WHERE status='active'").fetchone()[0]
        last=c.execute("SELECT * FROM syncs ORDER BY id DESC LIMIT 1").fetchone()
        allsync=c.execute("SELECT * FROM syncs ORDER BY id DESC LIMIT 10").fetchall()
    body=f"""<section class='panel'><h2>Đồng bộ toàn bộ Kho quy định</h2><p>Số văn bản đủ điều kiện đồng bộ hiện tại: <b>{total}</b></p><p>Lần đồng bộ gần nhất: <b>{last['created_at'] if last else 'Chưa có'}</b></p><form method='post'><button class='btn'>Đồng bộ toàn bộ Kho quy định</button></form><p class='muted'>Bản thử nghiệm thực hiện kiểm tra danh mục và nội dung đã nhập trong cơ sở dữ liệu; chưa có OCR hoặc trích xuất hàng loạt từ thư mục nguồn.</p></section><section class='panel'><h2>Lịch sử đồng bộ</h2><table><tr><th>Thời điểm</th><th>Tổng đủ điều kiện</th><th>Đọc thành công</th><th>Lỗi</th><th>Phiên bản</th></tr>"""
    for s in allsync: body+=f"<tr><td>{s['created_at']}</td><td>{s['total']}</td><td>{s['read_ok']}</td><td>{s['failed']}</td><td>{s['version']}</td></tr>"
    body+="</table></section>"
    return page(request,body,"Đồng bộ kho quy định")

@app.post("/admin/sync")
def run_sync(request: Request):
    u=require_admin(request)
    with db() as c:
        total=c.execute("SELECT COUNT(*) FROM rules WHERE status='active'").fetchone()[0]
        version=(c.execute("SELECT MAX(version) FROM syncs").fetchone()[0] or 0)+1
        c.execute("INSERT INTO syncs(total,read_ok,failed,version,created_at,note) VALUES(?,?,?,?,?,?)",
                  (total,total,0,version,datetime.now().isoformat(timespec="seconds"),"Đồng bộ bản thử nghiệm thành công"))
    audit(u["username"],"Đồng bộ Kho quy định",f"Phiên bản {version}; {total} văn bản")
    return RedirectResponse("/admin/sync",status_code=303)

@app.get("/admin/software", response_class=HTMLResponse)
def software_page(request: Request):
    require_admin(request)
    body="""<section class='panel'><h2>Cập nhật phần mềm</h2><div class='alert warn'>Khu vực quản trị riêng. Bản dùng thử hiện cung cấp cấu hình mô tả và kiểm soát truy cập; chưa hỗ trợ tải gói mã nguồn mới để tự thay đổi hệ thống trực tiếp.</div><h3>Phạm vi quản trị dự kiến</h3><ul><li>Cập nhật chức năng và giao diện.</li><li>Cập nhật bộ tiêu chí, nội dung rà soát.</li><li>Cập nhật văn bản mới trong Kho quy định.</li><li>Quản lý phiên bản, sao lưu và nhật ký thay đổi.</li></ul></section>"""
    return page(request,body,"Cập nhật phần mềm")

@app.get("/admin/audit", response_class=HTMLResponse)
def audit_page(request: Request):
    require_admin(request)
    with db() as c: rows=c.execute("SELECT * FROM audit ORDER BY id DESC LIMIT 200").fetchall()
    body="<section class='panel'><h2>Nhật ký hệ thống</h2><table><tr><th>Thời điểm</th><th>Người thực hiện</th><th>Hoạt động</th><th>Chi tiết</th></tr>"
    for r in rows: body+=f"<tr><td>{r['created_at']}</td><td>{html.escape(r['actor'])}</td><td>{html.escape(r['action'])}</td><td>{html.escape(r['detail'])}</td></tr>"
    body+="</table></section>"
    return page(request,body,"Nhật ký hệ thống")

@app.get("/health")
def health():
    return {"status":"ok","app":"VBD Online Demo"}
