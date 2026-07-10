from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "/Users/kinompungpound/Documents/RECIEPTWORK/outputs/Insight_Request_Hub_Manual_DB_Pipeline.docx"


INK = RGBColor(24, 36, 51)
MUTED = RGBColor(91, 102, 116)
BLUE = RGBColor(39, 91, 139)
DARK_BLUE = RGBColor(31, 77, 120)
AMBER = RGBColor(142, 94, 23)
BORDER = "D7DEE8"
FILL = "F4F7FA"
FILL_WARM = "FFF7EC"
HEADER_FILL = "E8EEF5"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, color=BORDER, size="6"):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:{}".format(edge)
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_geometry(table, widths):
    table.autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    grid = tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")
            margins = tc_pr.find(qn("w:tcMar"))
            if margins is None:
                margins = OxmlElement("w:tcMar")
                tc_pr.append(margins)
            for side, val in (("top", "90"), ("bottom", "90"), ("start", "140"), ("end", "140")):
                el = margins.find(qn(f"w:{side}"))
                if el is None:
                    el = OxmlElement(f"w:{side}")
                    margins.append(el)
                el.set(qn("w:w"), val)
                el.set(qn("w:type"), "dxa")


def set_run_font(run, size=None, bold=None, color=None):
    run.font.name = "Aptos"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Aptos")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Aptos")
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = color


def style_doc(doc):
    section = doc.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.header_distance = Inches(0.45)
    section.footer_distance = Inches(0.45)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Aptos"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Aptos")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Aptos")
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.12

    for name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 14, 7),
        ("Heading 2", 13, BLUE, 10, 5),
        ("Heading 3", 11.5, DARK_BLUE, 7, 3),
    ]:
        style = styles[name]
        style.font.name = "Aptos Display"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
        style.font.size = Pt(size)
        style.font.color.rgb = color
        style.font.bold = True
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True


def add_para(doc, text="", bold_prefix=None, style=None, color=None, size=None):
    p = doc.add_paragraph(style=style)
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        set_run_font(r, bold=True, color=color or INK, size=size)
        rest = text[len(bold_prefix):]
        if rest:
            r2 = p.add_run(rest)
            set_run_font(r2, color=color or INK, size=size)
    else:
        r = p.add_run(text)
        set_run_font(r, color=color or INK, size=size)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(item)
        set_run_font(r, size=10.3, color=INK)


def add_numbered(doc, items):
    for idx, item in enumerate(items, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.18)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{idx}.  {item}")
        set_run_font(r, size=10.3, color=INK)


def add_callout(doc, title, body):
    table = doc.add_table(rows=1, cols=1)
    set_table_geometry(table, [9000])
    cell = table.cell(0, 0)
    set_cell_shading(cell, FILL_WARM)
    set_cell_border(cell, color="E8C78D", size="5")
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    set_run_font(r, bold=True, color=AMBER, size=10.5)
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run(body)
    set_run_font(r2, color=INK, size=10.2)


def add_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    set_table_geometry(table, widths)
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_shading(hdr[i], HEADER_FILL)
        set_cell_border(hdr[i])
        hdr[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        set_run_font(r, bold=True, color=INK, size=9.7)
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_border(cells[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(value))
            set_run_font(r, color=INK, size=9.4)
    doc.add_paragraph()
    return table


def add_title_page(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Insight Request Hub")
    set_run_font(r, bold=True, color=BLUE, size=24)
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(16)
    r2 = p2.add_run("คู่มือระบบ, Database Design, Pipeline และบทบาท Data Admin")
    set_run_font(r2, color=MUTED, size=13)

    rows = [
        ("สถานะเอกสาร", "Draft สำหรับคุย requirement / ส่งต่อทีมพัฒนา"),
        ("เวอร์ชัน", "v0.1"),
        ("วันที่", "29 มิถุนายน 2026"),
        ("ระบบเป้าหมาย", "Laravel + PHP + SQL Database + CMU Account Login"),
        ("ภาษา UI", "ภาษาไทยเป็นหลัก, English เฉพาะคำ product/technical ที่จำเป็น"),
    ]
    add_table(doc, ["หัวข้อ", "รายละเอียด"], rows, [2200, 6800])
    add_callout(
        doc,
        "หลักคิดของระบบ",
        "ระบบนี้ไม่ใช่แค่ ticket รับงาน แต่เป็น workroom สำหรับเปลี่ยนคำขอ insight ให้กลายเป็นความรู้ขององค์กร พร้อมเห็นงาน, คนรับผิดชอบ, ตารางข้อมูลที่ใช้, output ที่ผลิต และ performance ของทีม data ได้ในที่เดียว",
    )


def build():
    doc = Document()
    style_doc(doc)
    add_title_page(doc)

    doc.add_heading("1. ภาพรวมระบบ", level=1)
    add_para(
        doc,
        "Insight Request Hub คือ web app ภายในสำหรับอาจารย์และบุคลากรที่ต้องการขอ insight, dashboard, report, clean dataset หรือคำแนะนำจากทีม data scientist โดยทุกงานจะถูกติดตามตั้งแต่ขอข้อมูลจนถึงส่งงานและเก็บเป็นคลังความรู้หลังปิดงาน",
    )
    add_bullets(
        doc,
        [
            "ผู้ใช้ login ด้วย CMU account แล้วเห็นหน้าตาม role ของตนเอง",
            "งานทุกชิ้นมีเจ้าของงาน, ผู้มอบหมาย, ผู้วิเคราะห์, ผู้ตรวจสอบ, ผู้เกี่ยวข้อง และ timeline ชัดเจน",
            "ไฟล์ส่งคืนมีอายุ 7 วัน แต่ metadata, tag, lineage และ performance เก็บไว้เพื่อวิเคราะห์งานของฝ่าย",
            "ระบบต้องเร็วพอสำหรับงานจริง จึงเน้น PHP/Laravel, SQL indexing, queue, cache และ component ที่ไม่หนัก",
        ],
    )

    doc.add_heading("2. ภาษาที่ใช้ในระบบ", level=1)
    add_table(
        doc,
        ["ส่วน", "ภาษาที่แนะนำ", "เหตุผล"],
        [
            ("Interface", "ไทยเป็นหลัก + English label สั้นบางจุด", "ผู้ใช้ส่วนใหญ่เป็นไทย แต่คำอย่าง Insight, Sprint, Data Map ใช้แล้วเข้าใจง่าย"),
            ("Code", "English", "มาตรฐาน dev, อ่านร่วมกับ package/library ได้ง่าย"),
            ("Database", "English snake_case", "ลดปัญหา encoding และง่ายต่อ migration/query เช่น job_status_logs"),
            ("Comment ใน code", "English หรือไทยเฉพาะ business rule", "technical comment ใช้ English; rule เฉพาะหน่วยงานอาจเสริมไทยได้"),
            ("คู่มือผู้ใช้", "ไทย", "เหมาะกับการอบรมและ rollout ภายใน"),
            ("Tag", "รองรับไทย/อังกฤษ", "บาง tag เป็น domain English เช่น dashboard, QA, enrollment แต่ค้นไทยได้ด้วย"),
        ],
        [1600, 2600, 4800],
    )

    doc.add_heading("3. บทบาทผู้ใช้และสิทธิ์", level=1)
    add_table(
        doc,
        ["Role", "ผู้ใช้หลัก", "ทำอะไรได้"],
        [
            ("Requester", "อาจารย์/บุคลากรทุกคน", "สร้างคำขอ, แนบไฟล์, เลือก CC, ตอบคำถามเพิ่ม, รับไฟล์, comment, accept หรือ request revision"),
            ("Assigner", "อ. พินสุดา", "ดู queue งานใหม่, จัด priority, assign ให้ data scientist, monitor capacity"),
            ("Data Scientist", "อติกานต์ / มาธวี", "รับงาน, อัปเดตสถานะ, ระบุ input/output lineage, tag งาน, อัปโหลด deliverable"),
            ("Reviewer", "นภาภรณ์", "ตรวจไฟล์ก่อนส่งคืน, approve หรือ request revision, บันทึกเหตุผล/ความเสี่ยง"),
            ("Data Admin", "ผู้ดูแลข้อมูลระบบ", "ดูแล dictionary, data source registry, table registry, tag rules, retention, data quality และสิทธิ์เข้าถึงข้อมูล"),
            ("System Admin", "อติกานต์", "จัดการ user, role, setting, dashboard, backup, deployment และ audit"),
        ],
        [1700, 2300, 5000],
    )

    doc.add_heading("4. Manual การใช้งานตาม Role", level=1)
    doc.add_heading("4.1 Requester", level=2)
    add_numbered(
        doc,
        [
            "เข้าสู่ระบบด้วย CMU account",
            "กด สร้างคำขอใหม่",
            "กรอก อยากรู้อะไร, จะนำไปใช้ทำอะไร, ข้อมูลตั้งต้น, output ที่อยากได้, วันเวลาที่ต้องการ และ CC",
            "ติดตามสถานะจากหน้า งานที่ฉันขอไว้",
            "หากทีม data ขอข้อมูลเพิ่ม ให้ตอบใน comment ของ job",
            "เมื่อได้รับไฟล์ ให้ดาวน์โหลดภายใน 7 วัน แล้วกดรับงานหรือขอตีกลับแก้ไข",
        ],
    )
    doc.add_heading("4.2 Assigner", level=2)
    add_numbered(
        doc,
        [
            "เปิดหน้า งานที่รอจัดสรร",
            "ดู due date, priority, requester unit, tag ที่ระบบ suggest และ workload ของทีม",
            "เลือก assign ให้ อติกานต์ หรือ มาธวี",
            "ระบบแจ้งเตือน data scientist แบบ in-app และ email เฉพาะกรณีสำคัญ",
            "ติดตามงานใกล้ overdue และ revision ใน dashboard",
        ],
    )
    doc.add_heading("4.3 Data Scientist", level=2)
    add_numbered(
        doc,
        [
            "เปิด Sprint Board และเลือก ของฉัน หรือ ทั้งทีม",
            "ลากงานระหว่างสถานะ New, Assigned, In Progress, Waiting for Info, Internal Review, Revision Requested, Ready to Deliver, Completed",
            "บันทึก input ที่ใช้ เช่น source system, database, table, fields, date range และ sensitivity",
            "บันทึก output ที่ผลิต เช่น report, dashboard, Excel, cleaned dataset, SQL query, derived table และ metric",
            "ใส่ tag และรับ tag ที่ระบบ suggest เพื่อทำคลังความรู้",
            "อัปโหลด deliverable แล้วกด ส่งให้หัวหน้างานตรวจ",
        ],
    )
    doc.add_heading("4.4 Reviewer", level=2)
    add_numbered(
        doc,
        [
            "เปิดคิว รอตรวจ",
            "ตรวจ brief, file, risk/sensitivity, data lineage และ revision history",
            "ถ้าผ่านให้ approve เพื่อปล่อยไฟล์ให้ requester และ CC",
            "ถ้าไม่ผ่านให้ request revision พร้อมเหตุผล",
            "บันทึก review category เพื่อใช้คำนวณ first-pass approval และ revision reason",
        ],
    )

    doc.add_heading("5. Workflow / Pipeline ของงาน", level=1)
    add_table(
        doc,
        ["Step", "สถานะ", "Owner", "ข้อมูลที่เกิดขึ้น"],
        [
            ("1", "New", "Requester", "job, requested_due_at, attachments, CC, initial tags"),
            ("2", "Assigned", "Assigner", "assigned_to, assigned_at, priority/category"),
            ("3", "In Progress", "Data Scientist", "work log, comments, input lineage"),
            ("4", "Waiting for Info", "Requester/Data Scientist", "questions, answers, extra files"),
            ("5", "Internal Review", "Data Scientist", "deliverable file, output lineage, suggested tags"),
            ("6", "Revision Requested", "Reviewer/Requester", "revision reason, comment, status log"),
            ("7", "Ready to Deliver", "Reviewer", "approval record, notification to requester/CC"),
            ("8", "Completed", "Requester/System", "acceptance, feedback, performance metrics, archive"),
            ("9", "Expired File", "Scheduler", "file unavailable after 7 days, metadata retained"),
        ],
        [700, 1800, 2100, 4400],
    )

    doc.add_heading("6. Data Pipeline เชิงเทคนิค", level=1)
    add_numbered(
        doc,
        [
            "Intake: Laravel controller รับ request, validate form, upload file เข้า private storage",
            "Auth: CMU OAuth/SAML login mapping กับ users และ roles",
            "Assignment: JobWorkflowService เปลี่ยนสถานะและเขียน job_status_logs",
            "Notification: event dispatch เข้า queue, ส่ง in-app ทันที และ email เฉพาะเหตุการณ์สำคัญหรือ digest",
            "Analysis: data scientist บันทึก lineage ก่อนส่งงานตรวจ",
            "Review: reviewer approve/reject แล้วระบบปล่อย deliverable หรือวนกลับ revision",
            "Archive: completed job ถูก index ด้วย tag, category, table, output type และ feedback",
            "Retention: scheduler หมดอายุไฟล์หลัง 7 วัน แต่คง metadata เพื่อ performance และ Data Map",
            "Reporting: dashboard query จาก indexed tables หรือ materialized summary table สำหรับโหลดเร็ว",
        ],
    )

    doc.add_heading("7. Database Design", level=1)
    add_para(doc, "แนะนำใช้ PostgreSQL ถ้าต้องการ query/analytics และ JSONB ที่ยืดหยุ่น หรือ MySQL 8 ถ้าทีมถนัดและ infrastructure พร้อมอยู่แล้ว ทั้งคู่ใช้กับ Laravel ได้ดี")
    add_table(
        doc,
        ["Module", "Tables หลัก", "หมายเหตุ"],
        [
            ("Identity", "users, roles, role_user", "นำเข้ารายชื่อจาก CSV และ mapping กับ CMU account"),
            ("Jobs", "jobs, job_cc, job_status_logs", "แกน workflow และ audit trail"),
            ("Files", "job_files, file_access_logs", "เก็บ path, expiry, uploader, file_type"),
            ("Comments", "job_comments, mentions", "thread ต่อ job และ mention notification"),
            ("Review", "job_reviews, revision_reasons", "approve/reject, first-pass approval"),
            ("Tags", "tags, job_tags, tag_suggestions, tag_rules", "manual tag และ suggested tag"),
            ("Lineage", "data_sources, databases, data_tables, data_fields, job_inputs, job_outputs", "ข้อมูลตั้งต้นและผลลัพธ์เพื่อ Data Map"),
            ("Notifications", "notifications, notification_preferences, email_digests", "ลด email spam ด้วย digest/preference"),
            ("Metrics", "performance_snapshots, job_feedback", "dashboard โหลดเร็วและดูย้อนหลังได้"),
            ("Admin", "settings, audit_logs, retention_policies", "system setting และ governance"),
        ],
        [1700, 3600, 3700],
    )

    doc.add_heading("8. Naming Convention", level=1)
    add_bullets(
        doc,
        [
            "Table: plural snake_case เช่น jobs, job_files, data_tables",
            "Column: snake_case เช่น requested_due_at, assigned_to, expires_at",
            "Enum/status: lowercase snake_case เช่น internal_review, revision_requested",
            "Model: PascalCase เช่น Job, JobFile, DataTable",
            "Service: JobWorkflowService, TagSuggestionService, NotificationService",
            "UI label: Thai natural wording เช่น งานที่รอจัดสรร, ส่งให้หัวหน้างานตรวจ, โครงข่ายข้อมูล",
        ],
    )

    doc.add_page_break()
    doc.add_heading("9. Data Admin ต้องดูแลอะไร", level=1)
    add_table(
        doc,
        ["พื้นที่ดูแล", "งานของ Data Admin", "ผลลัพธ์ที่ต้องได้"],
        [
            ("User directory", "ตรวจรายชื่อจาก CSV/CMU account, active/inactive, role mapping", "คนเข้าระบบถูกสิทธิ์และข้อมูลไม่ซ้ำ"),
            ("Tag dictionary", "รวม tag ซ้ำ, ตั้งคำไทย/อังกฤษ, กำหนดหมวด", "ค้นงานย้อนหลังได้จริง"),
            ("Data source registry", "บันทึกระบบต้นทาง, owner, sensitivity, table catalog", "รู้ว่าข้อมูลมาจากไหนและใครรับผิดชอบ"),
            ("Lineage quality", "ตรวจว่างาน completed มี input/output ครบ", "Data Map เชื่อถือได้"),
            ("Retention", "กำหนดอายุไฟล์, metadata, log, backup", "ลดความเสี่ยงข้อมูลค้างเกินจำเป็น"),
            ("Access control", "กำหนดใครเห็นไฟล์/lineage/sensitive table", "ข้อมูลสำคัญไม่รั่ว"),
            ("Data quality", "ตั้ง field required, duplicate check, naming rule", "ฐานข้อมูลสะอาดและ query ได้เร็ว"),
            ("Reporting", "ตรวจ metric และ dashboard definition", "performance ของฝ่ายอธิบายได้"),
        ],
        [1800, 4300, 2900],
    )

    doc.add_heading("10. Notification Policy", level=1)
    add_para(doc, "หลักคือ in-app เป็นค่าเริ่มต้น และ email เฉพาะเรื่องที่ต้อง action หรือรวมเป็น digest เพื่อลดความถี่")
    add_table(
        doc,
        ["เหตุการณ์", "แจ้งใคร", "ช่องทาง"],
        [
            ("New request", "Assigner", "In-app, daily digest"),
            ("Job assigned", "Data Scientist", "In-app + email important"),
            ("Due approaching", "Data Scientist, Assigner", "In-app + email important"),
            ("Need more info", "Requester", "In-app + email important"),
            ("Deliverable for review", "Reviewer", "In-app + email important"),
            ("Approved / ready", "Requester, CC", "In-app + email important"),
            ("Revision requested", "Data Scientist, Assigner", "In-app + email important"),
            ("Comment / mention", "Mentioned user", "In-app; email only if preference enabled"),
            ("File expiry approaching", "Requester, CC", "In-app; digest if not urgent"),
        ],
        [2500, 2900, 3600],
    )

    doc.add_heading("11. Laravel Architecture", level=1)
    add_bullets(
        doc,
        [
            "Controllers แยกตาม role: Requester, Assigner, Scientist, Reviewer, Admin",
            "Policies คุมสิทธิ์ระดับ job/file/lineage เช่น JobPolicy, JobFilePolicy",
            "Services เก็บ business logic: JobWorkflowService, FileRetentionService, TagSuggestionService, DataLineageService",
            "Jobs/Queues สำหรับ notification, digest email, file expiry, performance snapshot",
            "Scheduler รันทุกวันเพื่อตรวจ due approaching, expire files, generate digest",
            "Storage ใช้ private disk; download ผ่าน signed route ไม่เปิด public path",
        ],
    )

    doc.add_heading("12. MVP Roadmap", level=1)
    add_table(
        doc,
        ["Phase", "ขอบเขต", "เป้าหมาย"],
        [
            ("MVP 1", "Login, roles, request form, assignment, sprint board, review, deliverable", "ระบบรับงานถึงส่งงานใช้ได้จริง"),
            ("MVP 2", "Comment, notification, CC, file expiry, feedback", "การสื่อสารครบและลด email"),
            ("MVP 3", "Tag, category, completed archive, performance dashboard", "เริ่มวัดผลงานและค้นย้อนหลัง"),
            ("MVP 4", "Data lineage, data source registry, Data Map", "สร้าง institutional knowledge และฐานข้อมูลสำหรับฝ่าย"),
            ("MVP 5", "Advanced suggestion, digest tuning, export report", "ทำให้ระบบฉลาดขึ้นและพร้อมรายงานผู้บริหาร"),
        ],
        [1000, 5600, 2400],
    )

    doc.add_heading("13. Acceptance Checklist", level=1)
    add_bullets(
        doc,
        [
            "ผู้ใช้ login ด้วย CMU account และ role mapping ถูกต้อง",
            "Requester ส่ง request พร้อม due date, file, CC ได้",
            "Assigner เห็น queue และ assign ให้ data scientist ได้",
            "Data scientist บันทึก lineage และอัปโหลด deliverable ได้",
            "Reviewer approve/revision ก่อนปล่อยไฟล์ได้",
            "ไฟล์ deliverable หมดอายุหลัง 7 วันโดย metadata ยังอยู่",
            "Completed job ค้นได้จาก tag, category, table, output type",
            "Notification ไม่ spam email และตั้ง preference ได้",
            "Performance dashboard โหลดเร็วและอธิบาย metric ได้",
            "Data Admin จัดการ dictionary, registry, retention และ data quality ได้",
        ],
    )

    for section in doc.sections:
        header = section.header.paragraphs[0]
        header.text = "Insight Request Hub | Manual, DB, Pipeline"
        header.runs[0].font.size = Pt(9)
        header.runs[0].font.color.rgb = MUTED
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer.text = "Draft v0.1"
        footer.runs[0].font.size = Pt(9)
        footer.runs[0].font.color.rgb = MUTED

    doc.save(OUT)


if __name__ == "__main__":
    build()
