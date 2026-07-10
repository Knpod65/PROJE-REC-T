from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path("/Users/kinompungpound/Documents/RECIEPTWORK")
OUT = ROOT / "outputs" / "Insight_Request_Hub_IT_Supervisor_Brief.docx"
SCREEN_DIR = ROOT / "outputs" / "system_brief_screenshots"

INK = RGBColor(28, 39, 54)
MUTED = RGBColor(93, 105, 120)
BLUE = RGBColor(35, 91, 142)
DARK_BLUE = RGBColor(25, 71, 112)
AMBER = RGBColor(146, 97, 25)
BORDER = "D8E0EA"
HEADER_FILL = "E8EEF5"
WARM_FILL = "FFF7E8"
PALE_BLUE = "F5F8FC"


def qfont(run, size=None, bold=None, color=None):
    run.font.name = "Aptos"
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{key}"), "Aptos")
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def borders(cell, color=BORDER, size="6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.first_child_found_in("w:tcBorders")
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        el = tc_borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            tc_borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def set_table_widths(table, widths):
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
    tbl_ind.set(qn("w:w"), "90")
    tbl_ind.set(qn("w:type"), "dxa")
    grid = tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for w in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(w))
        grid.append(col)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[i]))
            tc_w.set(qn("w:type"), "dxa")
            margins = tc_pr.find(qn("w:tcMar"))
            if margins is None:
                margins = OxmlElement("w:tcMar")
                tc_pr.append(margins)
            for side, val in (("top", "80"), ("bottom", "80"), ("start", "120"), ("end", "120")):
                el = margins.find(qn(f"w:{side}"))
                if el is None:
                    el = OxmlElement(f"w:{side}")
                    margins.append(el)
                el.set(qn("w:w"), val)
                el.set(qn("w:type"), "dxa")


def style_doc(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.62)
    section.bottom_margin = Inches(0.58)
    section.left_margin = Inches(0.62)
    section.right_margin = Inches(0.62)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Aptos"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
    normal.font.size = Pt(10.4)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.10

    for name, size, color, before, after in [
        ("Heading 1", 15.5, BLUE, 12, 6),
        ("Heading 2", 12.6, BLUE, 8, 4),
        ("Heading 3", 11.2, DARK_BLUE, 6, 2),
    ]:
        st = styles[name]
        st.font.name = "Aptos Display"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True


def para(doc, text="", style=None, size=None, color=None, bold=False):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    qfont(r, size=size, bold=bold, color=color or INK)
    return p


def bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(item)
        qfont(r, size=10.1, color=INK)


def numbers(doc, items):
    for i, item in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2)
        p.paragraph_format.first_line_indent = Inches(-0.2)
        p.paragraph_format.space_after = Pt(2.4)
        r = p.add_run(f"{i}.  {item}")
        qfont(r, size=10.1, color=INK)


def table(doc, headers, rows, widths):
    t = doc.add_table(rows=1, cols=len(headers))
    set_table_widths(t, widths)
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        shade(cell, HEADER_FILL)
        borders(cell)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        qfont(r, size=9.4, bold=True, color=INK)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            borders(cells[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            qfont(r, size=9.15, color=INK)
    doc.add_paragraph()
    return t


def callout(doc, title, body):
    t = doc.add_table(rows=1, cols=1)
    set_table_widths(t, [10100])
    cell = t.cell(0, 0)
    shade(cell, WARM_FILL)
    borders(cell, color="E6C37C", size="5")
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    qfont(r, size=10.3, bold=True, color=AMBER)
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run(body)
    qfont(r2, size=10.0, color=INK)
    doc.add_paragraph()


def add_title(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("Insight Request Hub")
    qfont(r, size=25, bold=True, color=BLUE)
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(12)
    r2 = p2.add_run("สรุประบบสำหรับคุยกับ IT และหัวหน้างาน")
    qfont(r2, size=14, color=MUTED)
    table(
        doc,
        ["หัวข้อ", "รายละเอียด"],
        [
            ("ประเภทเอกสาร", "Meeting handout / System brief"),
            ("สถานะระบบ", "Clickable prototype สำหรับทดลอง flow ยังไม่ใช่ระบบ production"),
            ("กลุ่มผู้อ่าน", "IT, หัวหน้างาน, ผู้มอบหมายงาน, ทีม Data"),
            ("วันที่", "2 กรกฎาคม 2026"),
        ],
        [2200, 7900],
    )
    callout(
        doc,
        "ใจความสำคัญ",
        "ระบบนี้ออกแบบให้รับคำขอ insight จากอาจารย์และบุคลากร แล้วติดตามตั้งแต่มอบหมาย วิเคราะห์ ตรวจ ส่งคืน จนเก็บเป็นคลังความรู้และ performance ของฝ่าย",
    )


def add_summary_sections(doc):
    doc.add_heading("1. ภาพรวมระบบ", level=1)
    para(
        doc,
        "Insight Request Hub คือระบบภายในสำหรับรับคำขอด้านข้อมูล เช่น insight, dashboard, report, clean dataset หรือคำถามวิเคราะห์ข้อมูลจากอาจารย์และบุคลากร ผู้ใช้เข้าสู่ระบบด้วย CMU account จากนั้นคำขอจะถูกมอบหมายให้ทีม Data Scientist ทำงาน ตรวจโดยหัวหน้างาน และส่งผลลัพธ์กลับให้ผู้ขอ",
    )
    bullets(
        doc,
        [
            "ช่วยให้เห็นสถานะงานและผู้รับผิดชอบชัดเจน",
            "ลดการตามงานผ่านอีเมลหรือแชตกระจัดกระจาย",
            "เก็บงานที่เสร็จแล้วเป็นคลังความรู้ของฝ่าย",
            "บันทึกว่าแต่ละงานใช้ข้อมูลจากตารางใด และได้ output อะไร",
            "ใช้เป็นฐานข้อมูล performance ของทีม Data ได้",
        ]
    )

    doc.add_heading("2. ตอนนี้ทำถึงจุดไหนแล้ว", level=1)
    table(
        doc,
        ["ทำแล้วใน prototype", "สถานะ", "หมายเหตุ"],
        [
            ("Clickable prototype", "ทำแล้ว", "กดทดลอง flow หลักได้"),
            ("Login / Role picker", "ทำแล้วแบบ mockup", "ยังไม่ได้เชื่อม CMU account จริง"),
            ("Dashboard ตาม role", "ทำแล้ว", "ผู้ใช้แต่ละกลุ่มเห็นหน้าต่างกัน"),
            ("สร้าง request / assign / sprint board", "ทำแล้ว", "ใช้ข้อมูลตัวอย่าง"),
            ("Job detail / comment / deliverable", "ทำแล้ว", "upload เป็น flow สาธิต"),
            ("Review / approve / request revision", "ทำแล้ว", "ยังไม่ส่งไฟล์จริง"),
            ("Tag / suggested tag / data lineage", "ทำแล้ว", "เป็นข้อมูลสาธิตเพื่อออกแบบฐานข้อมูล"),
            ("Data Map / Knowledge Archive / Performance", "ทำแล้ว", "ช่วยคุยภาพรวมกับหัวหน้างาน"),
            ("localStorage / reset demo / privacy mode", "ทำแล้ว", "ช่วยให้คนทดลองได้ง่าย"),
            ("Production backend", "ยังไม่ทำ", "ต้องคุย IT เรื่อง Laravel, database, auth, hosting"),
        ],
        [3400, 1700, 5000],
    )

    doc.add_heading("3. ใช้ภาษาอะไรในช่วงไหน", level=1)
    para(doc, "หลักคือ สิ่งที่ผู้ใช้เห็นควรเป็นภาษาไทยให้มากที่สุด ส่วน code, database และ API ใช้ภาษาอังกฤษตามมาตรฐานการพัฒนา")
    table(
        doc,
        ["ช่วง/ส่วนของระบบ", "ภาษาที่ใช้", "เหตุผล"],
        [
            ("หน้าจอผู้ใช้", "ไทยเป็นหลัก", "ผู้ใช้ส่วนใหญ่เป็นไทย อ่านแล้วเข้าใจทันที"),
            ("ชื่อคน/หน่วยงาน", "ตามข้อมูลจริง", "ไม่แปลชื่อและหน่วยงาน"),
            ("คำ product บางคำ", "ใช้ English ได้บางคำ", "เช่น Insight, Dashboard, Sprint, Data Map ถ้าผู้ใช้คุ้นแล้ว"),
            ("Comment / แจ้งเตือน", "ไทย", "ลดความสับสนและเป็นภาษาการทำงานจริง"),
            ("คู่มือ/อบรม", "ไทย", "ใช้สื่อสารกับทีมและหัวหน้างาน"),
            ("Code", "English", "มาตรฐานทีม dev และอ่านร่วมกับ framework ได้ง่าย"),
            ("Database table/column", "English snake_case", "ลดปัญหา encoding และช่วยให้ migration/query เป็นมาตรฐาน"),
            ("API / Service name", "English", "เช่น JobWorkflowService, NotificationService"),
            ("Tag", "ไทยและอังกฤษ", "ค้นงานได้ทั้งคำไทยและคำ domain เช่น QA, dashboard, enrollment"),
        ],
        [2600, 2500, 5000],
    )

    doc.add_heading("4. Flow ของงาน", level=1)
    numbers(
        doc,
        [
            "ผู้ใช้เข้าสู่ระบบด้วย CMU account",
            "ผู้ใช้สร้างคำขอใหม่ พร้อมแนบไฟล์และระบุวันเวลาที่ต้องการ",
            "ระบบแจ้งผู้มอบหมายงาน",
            "ผู้มอบหมายงานตรวจคำขอและ assign ให้ Data Scientist",
            "Data Scientist รับงานและทำงานบน sprint board",
            "ถ้าข้อมูลไม่พอ สามารถขอข้อมูลเพิ่มจากผู้ขอ",
            "Data Scientist บันทึก input/output lineage แล้ว upload deliverable",
            "หัวหน้างานตรวจผลงานก่อนปล่อยให้ผู้ขอเห็น",
            "ถ้าผ่าน ระบบส่งคืนผู้ขอและ CC",
            "ถ้าไม่ผ่าน ตีกลับแก้ไขใน job เดิม",
            "ผู้ขอกดรับงานหรือขอแก้ไขเพิ่ม",
            "เมื่อเสร็จ ระบบเก็บเป็น completed job และ knowledge archive",
            "ไฟล์ส่งคืนหมดอายุหลัง 7 วัน แต่ metadata, tag, lineage และ performance ยังเก็บไว้",
        ],
    )

    doc.add_heading("5. Role และหน้าที่", level=1)
    table(
        doc,
        ["Role", "ใคร", "หน้าที่หลัก", "หน้าที่ในระบบ"],
        [
            ("Requester", "อาจารย์/บุคลากร", "ส่งคำขอและรับผลงาน", "สร้าง request, แนบไฟล์, comment, accept หรือขอแก้ไข"),
            ("Assigner", "อ. พินสุดา", "คัดกรองและมอบหมายงาน", "ดู queue, จัด priority, assign ให้ Data Scientist"),
            ("Data Scientist", "อติกานต์, มาธวี", "วิเคราะห์และผลิตผลงาน", "อัปเดตสถานะ, บันทึก lineage, tag งาน, upload deliverable"),
            ("Reviewer", "นภาภรณ์", "ตรวจงานก่อนส่งคืน", "approve หรือ request revision พร้อมเหตุผล"),
            ("Data Admin", "ผู้ดูแลข้อมูลระบบ", "ดูแลข้อมูลอ้างอิงและคุณภาพข้อมูล", "ดูแล tag, data source registry, table/field, retention, privacy"),
            ("System Admin", "ผู้ดูแลระบบ", "ดูแลระบบและสิทธิ์", "จัดการ user, role, setting, audit, backup, deployment"),
        ],
        [1400, 1900, 3000, 3800],
    )
    callout(
        doc,
        "Data Admin คืออะไร",
        "Data Admin ไม่ได้ทำแค่เพิ่มผู้ใช้ แต่ช่วยให้ข้อมูลในระบบน่าเชื่อถือ เช่น tag ไม่ซ้ำ, ตารางข้อมูลมีเจ้าของ, งานที่ปิดแล้วมี input/output ครบ และ Data Map กับ performance dashboard ใช้ตัดสินใจได้จริง",
    )

    doc.add_heading("6. Database แบบเข้าใจง่าย", level=1)
    para(doc, "แนะนำใช้ PostgreSQL หรือ MySQL 8 โดยให้ IT เลือกตามมาตรฐาน infrastructure ที่ดูแลง่ายที่สุด Laravel รองรับได้ทั้งสองแบบ")
    table(
        doc,
        ["กลุ่มข้อมูล", "เก็บอะไร", "ตัวอย่าง table", "ใช้เพื่ออะไร"],
        [
            ("ผู้ใช้และสิทธิ์", "รายชื่อ, role, การเข้าใช้งาน", "users, roles, role_user", "ให้แต่ละคนเห็นเฉพาะงานที่เกี่ยวข้อง"),
            ("งานและสถานะ", "คำขอ, ผู้รับผิดชอบ, timeline", "jobs, job_cc, job_status_logs", "ติดตามงานตั้งแต่เปิดจนปิด"),
            ("ไฟล์และคอมเมนต์", "ไฟล์ต้นทาง, ไฟล์ส่งคืน, comment", "job_files, job_comments", "สื่อสารและส่งงานในระบบเดียว"),
            ("การตรวจงาน", "ผลตรวจ, เหตุผลแก้ไข", "job_reviews, revision_reasons", "คุมคุณภาพก่อนส่งคืนผู้ขอ"),
            ("ความรู้ของงาน", "tag, แหล่งข้อมูล, ตาราง, output", "tags, job_tags, data_sources, data_tables, job_inputs, job_outputs", "ค้นงานย้อนหลังและทำ Data Map"),
            ("แจ้งเตือนและ performance", "notification, feedback, metric", "notifications, notification_preferences, job_feedback, performance_snapshots, audit_logs", "ลดอีเมลถี่และทำรายงานผลงาน"),
        ],
        [1900, 2600, 3200, 2400],
    )

    doc.add_heading("7. สิ่งที่ต้องคุยกับ IT ต่อ", level=1)
    bullets(
        doc,
        [
            "วิธีเชื่อม CMU account จริง เช่น OAuth/SAML",
            "จะใช้ PostgreSQL หรือ MySQL 8",
            "server / hosting ภายในคณะหรือมหาวิทยาลัย",
            "file storage และ policy ไฟล์หมดอายุ 7 วัน",
            "สิทธิ์การเข้าถึงไฟล์และข้อมูล sensitive",
            "email notification แบบ important-only และ daily digest",
            "backup, audit log และ security review",
            "migration รายชื่อจาก CSV และการ sync user ในอนาคต",
            "แผน deploy จาก prototype ไป Laravel production",
        ],
    )

    doc.add_heading("8. สิ่งที่ต้องคุยกับหัวหน้างาน", level=1)
    bullets(
        doc,
        [
            "ใครเป็นผู้มอบหมายงานหลักและสำรอง",
            "ใครเป็น reviewer ขั้นสุดท้าย",
            "SLA หรือระยะเวลางานแต่ละประเภท",
            "หมวดหมู่งานที่ต้องวัด performance",
            "ข้อมูลอะไรถือว่า sensitive",
            "ใครมีสิทธิ์เห็น Data Map",
            "ต้องการรายงาน performance รายเดือนแบบไหน",
            "กระบวนการเมื่องานถูกตีกลับแก้ไข",
        ],
    )


SCREENSHOTS = [
    ("A. หน้ารวม / การเข้าใช้งาน", "01_login.png", "Login", "ทุกคน", "เข้าสู่ระบบด้วย CMU account ใน production; ใน prototype เป็น mockup"),
    ("A. หน้ารวม / การเข้าใช้งาน", "02_role_picker.png", "Role picker", "ผู้ทดลองระบบ", "เลือกมุมมองของแต่ละ role เพื่อสาธิต flow"),
    ("B. Requester", "03_requester_dashboard.png", "Requester dashboard", "อาจารย์/บุคลากร", "ดูคำขอของตนเองและสถานะงาน"),
    ("B. Requester", "04_requester_new_request_form.png", "New request form", "อาจารย์/บุคลากร", "ส่งคำขอ insight พร้อมข้อมูลตั้งต้น วันเวลา และ CC"),
    ("B. Requester", "05_requester_job_detail.png", "Job detail", "อาจารย์/บุคลากร", "ติดตามรายละเอียดงาน comment และไฟล์ส่งมอบ"),
    ("C. Assigner", "06_assigner_queue.png", "Assigner queue", "อ. พินสุดา", "ดูคิวงานใหม่และ workload ก่อนมอบหมาย"),
    ("D. Data Scientist", "07_data_scientist_sprint_board.png", "Sprint board", "อติกานต์/มาธวี", "ติดตามงานตามสถานะและจัดลำดับงานในทีม"),
    ("D. Data Scientist", "08_data_scientist_job_detail_lineage.png", "Job detail + Data Lineage", "Data Scientist", "บันทึก tag, input table และ output ที่ผลิตจากงาน"),
    ("E. Reviewer", "09_reviewer_queue.png", "Review queue", "นภาภรณ์", "ตรวจไฟล์ ส่งอนุมัติ หรือขอแก้ไข"),
    ("F. Admin / Data Admin", "10_admin_console_users.png", "Admin console", "System Admin / Data Admin", "จัดการผู้ใช้และสิทธิ์"),
    ("F. Admin / Data Admin", "11_admin_tag_dictionary.png", "Tag dictionary", "Data Admin", "ดูแลคำ tag และหมวดหมู่งาน"),
    ("F. Admin / Data Admin", "12_admin_data_sources.png", "Data source registry", "Data Admin", "ดูแลทะเบียนแหล่งข้อมูล ตาราง และเจ้าของข้อมูล"),
    ("F. Admin / Data Admin", "13_admin_notification_settings.png", "Notification settings", "Admin / IT", "ตั้งค่าการแจ้งเตือนและลดอีเมลถี่"),
    ("F. Admin / Data Admin", "14_admin_retention_settings.png", "Retention settings", "Admin / IT / Data Admin", "กำหนดอายุไฟล์ นโยบาย privacy และ reset demo"),
    ("G. Management / Performance", "15_performance_dashboard.png", "Performance dashboard", "หัวหน้างาน / ทีม Data", "ดู workload, on-time, revision, tag และ performance"),
    ("G. Management / Performance", "16_knowledge_archive.png", "Knowledge archive", "ทีม Data / หัวหน้างาน", "ค้นงานที่เสร็จแล้วจาก tag, table, analyst และ output"),
    ("G. Management / Performance", "17_data_map.png", "Data Map", "Data Admin / หัวหน้างาน", "ดูโครงข่ายงาน ตารางข้อมูล output และคนที่เกี่ยวข้อง"),
    ("G. Management / Performance", "18_notification_drawer.png", "Notification drawer", "ทุก role", "ดูแจ้งเตือนแบบ grouped และลดการส่งอีเมลถี่"),
]


def add_screenshots(doc):
    doc.add_page_break()
    doc.add_heading("9. ภาพหน้าจอจาก Prototype", level=1)
    para(doc, "ภาพต่อไปนี้แยกตามกลุ่มผู้ใช้งาน แต่ละภาพรักษาอัตราส่วนเดิมและใส่ไม่เกินหนึ่งหน้าต่อภาพ")
    current_group = None
    for group, filename, title, who, purpose in SCREENSHOTS:
        doc.add_page_break()
        if group != current_group:
            p = para(doc, group, size=12.2, color=BLUE, bold=True)
            p.paragraph_format.space_after = Pt(4)
            current_group = group
        p = para(doc, title, size=11.5, color=INK, bold=True)
        p.paragraph_format.space_after = Pt(2)
        para(doc, f"ผู้ใช้: {who}", size=9.6, color=MUTED)
        para(doc, f"ใช้ทำอะไร: {purpose}", size=9.6, color=MUTED)
        para(doc, "สถานะ prototype: ใช้งานได้ใน mockup / ยังไม่เชื่อม backend จริง", size=9.2, color=AMBER)
        image_path = SCREEN_DIR / filename
        if image_path.exists():
            pic_p = doc.add_paragraph()
            pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = pic_p.add_run()
            run.add_picture(str(image_path), width=Inches(6.75))
        else:
            callout(doc, "ยังไม่มีภาพ", f"ไม่พบไฟล์ {filename}")


def finalize(doc):
    for section in doc.sections:
        header = section.header.paragraphs[0]
        header.text = "Insight Request Hub | System Brief"
        header.runs[0].font.size = Pt(8.5)
        header.runs[0].font.color.rgb = MUTED
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer.text = "Prototype brief · 2 ก.ค. 2026"
        footer.runs[0].font.size = Pt(8.5)
        footer.runs[0].font.color.rgb = MUTED


def build():
    doc = Document()
    style_doc(doc)
    add_title(doc)
    add_summary_sections(doc)
    add_screenshots(doc)
    finalize(doc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)


if __name__ == "__main__":
    build()
