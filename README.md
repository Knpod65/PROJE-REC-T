# Insight Request Hub

ระบบต้นแบบสำหรับรับคำขอ insight / dashboard / report / งานวิเคราะห์ข้อมูลจากอาจารย์และบุคลากร แล้วติดตามตั้งแต่การขอข้อมูล มอบหมาย วิเคราะห์ ตรวจ ส่งคืน จนเก็บเป็นคลังความรู้ของฝ่าย

## สถานะปัจจุบัน

- มี clickable prototype แบบ static HTML
- มีเอกสาร Word สำหรับคุยกับ IT และหัวหน้างาน
- มีเอกสาร manual / database / pipeline brief
- มี screenshots แยกตามกลุ่มผู้ใช้งาน
- ยังไม่ใช่ production system
- ยังไม่ได้เชื่อม CMU account จริง
- ยังไม่ได้เชื่อม database จริง
- ข้อมูลใน prototype เป็นข้อมูลตัวอย่าง / mockup

## ไฟล์สำคัญ

- `claude_design/Insight Request Hub.html` - ไฟล์ HTML ต้นฉบับที่ export จาก Claude Design
- `prototype/index.html` - clickable prototype
- `outputs/Insight_Request_Hub_IT_Supervisor_Brief.docx` - brief สำหรับคุย IT และหัวหน้างาน
- `outputs/Insight_Request_Hub_Manual_DB_Pipeline.docx` - manual, database design, pipeline และ Data Admin
- `outputs/system_brief_screenshots/` - ภาพหน้าจอ prototype แยกตามหน้าจอ
- `build_doc/` - scripts สำหรับสร้างเอกสาร Word

## แนวทางภาษา

- UI ผู้ใช้: ภาษาไทยเป็นหลัก
- ชื่อคน/หน่วยงาน: ใช้ตามข้อมูลจริง
- Product terms บางคำ: ใช้ English ได้ เช่น Insight, Dashboard, Sprint, Data Map
- Code/API/Service: English
- Database table/column: English `snake_case`
- คู่มือ/อบรม: ภาษาไทย

## Workflow หลัก

1. ผู้ใช้เข้าสู่ระบบด้วย CMU account
2. ผู้ใช้สร้างคำขอใหม่
3. ผู้มอบหมายงาน assign ให้ Data Scientist
4. Data Scientist วิเคราะห์และบันทึก input/output lineage
5. อัปโหลด deliverable
6. Reviewer ตรวจ approve หรือ request revision
7. ส่งคืนผู้ขอและ CC
8. ปิดงานและเก็บเป็น completed job / knowledge archive
9. ไฟล์ส่งคืนหมดอายุหลัง 7 วัน แต่ metadata, tag, lineage และ performance ยังอยู่

## Role หลัก

- Requester: อาจารย์/บุคลากรที่ส่งคำขอ
- Assigner: ผู้มอบหมายงาน
- Data Scientist: ผู้วิเคราะห์ข้อมูล
- Reviewer: ผู้ตรวจสอบก่อนส่งคืน
- Data Admin: ผู้ดูแล tag, data source registry, table/field registry, retention และ data quality
- System Admin: ผู้ดูแลระบบ สิทธิ์ และ deployment

## Database แบบย่อ

แนะนำ PostgreSQL หรือ MySQL 8 ตามมาตรฐานของ IT

- ผู้ใช้และสิทธิ์: `users`, `roles`, `role_user`
- งานและสถานะ: `jobs`, `job_cc`, `job_status_logs`
- ไฟล์และคอมเมนต์: `job_files`, `job_comments`
- การตรวจงาน: `job_reviews`, `revision_reasons`
- ความรู้ของงาน: `tags`, `job_tags`, `data_sources`, `data_tables`, `job_inputs`, `job_outputs`
- แจ้งเตือนและ performance: `notifications`, `notification_preferences`, `job_feedback`, `performance_snapshots`, `audit_logs`

## สิ่งที่ต้องคุยกับ IT ต่อ

- วิธีเชื่อม CMU account จริง เช่น OAuth/SAML
- เลือก PostgreSQL หรือ MySQL 8
- server / hosting ภายใน
- private file storage และ policy ไฟล์หมดอายุ 7 วัน
- สิทธิ์การเข้าถึงไฟล์และข้อมูล sensitive
- email notification แบบ important-only / daily digest
- backup, audit log, security review
- migration/sync รายชื่อบุคลากร
- deployment plan สำหรับ Laravel production

## หมายเหตุเรื่องข้อมูลส่วนบุคคล

โปรเจกต์นี้มีชื่อบุคลากร/อาจารย์และข้อมูลจาก directory สำหรับสาธิต ควรเก็บ repository เป็น private และไม่แชร์ public link ภายนอกทีมโดยไม่ทำ privacy masking ก่อน
