from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "reports" / "UCS553_CPMS_Final_Report.docx"
DIAGRAMS = ROOT / "docs" / "diagrams" / "export"


def title(doc, text, level=1):
    return doc.add_heading(text, level=level)


def para(doc, text, bold_prefix=None):
    p = doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        p.add_run(bold_prefix).bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for cell, value in zip(t.rows[0].cells, headers):
        cell.text = value
    for row in rows:
        cells = t.add_row().cells
        for cell, value in zip(cells, row):
            cell.text = value
    return t


def diagram(doc, filename, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(DIAGRAMS / filename), width=Inches(6.1))
    c = doc.add_paragraph(caption)
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.runs[0].italic = True


def page_break(doc):
    doc.add_page_break()


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.75)
section.bottom_margin = Inches(0.75)
styles = doc.styles
styles["Normal"].font.name = "Times New Roman"
styles["Normal"].font.size = Pt(11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Campus Permission Management System\n")
r.bold = True; r.font.size = Pt(22)
r = p.add_run("UCS553 — Enterprise Web Application\nMini-Project Report")
r.font.size = Pt(16)
for line in ["", "Submitted by: ________________________________", "Roll Number(s): ________________________________", "Department: ________________________________", "Faculty Guide: ________________________________", "Institution: Thapar Institute of Engineering & Technology", "Submission Date: 2 December 2026"]:
    q = doc.add_paragraph(line); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
page_break(doc)

title(doc, "Abstract")
para(doc, "The Campus Permission Management System (CPMS) is a Java desktop application that digitises permission requests raised by campus clubs and societies. It replaces paper forms and informal email chains with a traceable workflow. A club representative creates a request, the assigned faculty advisor reviews it, the DOSA office performs the second review, and the Associate Dean makes the final decision. Each decision is recorded with its actor, timestamp and remarks.")
para(doc, "The system uses JavaFX for its user interface, MySQL for relational persistence and JDBC for database access. It enforces role-specific access, preserves an approval audit trail, stores attachment metadata, and provides backup/export facilities.")
title(doc, "Table of Contents")
for item in ["1. Introduction", "2. System Design", "3. Implementation", "4. Results and Verification", "5. Conclusion", "References"]:
    doc.add_paragraph(item, style="List Number")

page_break(doc); title(doc, "Chapter 1 — Introduction")
title(doc, "1.1 Problem Statement", 2)
para(doc, "Campus societies require permission to organise events, use facilities or conduct activities. A manual workflow makes pending ownership, status and historical decisions difficult to identify. It risks approvals being bypassed, documents being misplaced, and rejection reasons not reaching applicants.")
title(doc, "1.2 Objectives", 2)
for item in ["Provide a single system for creating and tracking permission requests.", "Enforce Faculty Advisor → DOSA Representative → Associate Dean approval order.", "Restrict each role to its authorised requests and actions.", "Maintain a durable approval history with remarks.", "Support attachments, request backup and human-readable exports."]:
    doc.add_paragraph(item, style="List Bullet")
title(doc, "1.3 Scope", 2)
para(doc, "The solution supports Club/Society Representatives, Faculty Advisors, DOSA Representatives and the Associate Dean. It includes database-managed permission categories, draft requests, approvals, rejections and local attachment storage. CPMS is a JavaFX desktop application.")

page_break(doc); title(doc, "Chapter 2 — System Design")
title(doc, "2.1 Architecture", 2); para(doc, "CPMS uses a four-layer design: JavaFX presentation, service-layer rules, DAO/JDBC persistence and MySQL storage. Attachments and backups use local filesystem storage."); diagram(doc, "architecture-diagram.png", "Figure 2.1: CPMS layered architecture")
title(doc, "2.2 Use Cases", 2); para(doc, "Representatives create and track requests, upload documents and export backups. Reviewers inspect queues and approve or reject with remarks."); diagram(doc, "use-case-diagram.png", "Figure 2.2: CPMS use cases by role")
title(doc, "2.3 Class Design", 2); para(doc, "Core entities are User, Society, PermissionType, PermissionRequest, Approval and Attachment. Services separate authentication, requests, approvals, attachments, dashboards and backups."); diagram(doc, "class-diagram.png", "Figure 2.3: Key domain and service classes")

page_break(doc); title(doc, "2.4 Request Lifecycle", 2); para(doc, "A request may be saved as DRAFT or submitted to faculty. It progresses through faculty, DOSA and Associate Dean approval. A rejection terminates progression and requires remarks."); diagram(doc, "activity-diagram.png", "Figure 2.4: Permission-request activity flow")
title(doc, "2.5 Database Design", 2); para(doc, "The schema uses Users, Societies, Permission_Types, Requests, Approvals and Attachments. Foreign keys, check constraints and indexes preserve data integrity and support queue queries."); diagram(doc, "er-diagram.png", "Figure 2.5: CPMS entity-relationship diagram")
table(doc, ["Table", "Responsibility"], [["Users", "Accounts, BCrypt password hashes, roles and society link."], ["Societies", "Society details and assigned faculty advisor."], ["Permission_Types", "Active database-driven request categories."], ["Requests", "Request details and current workflow status."], ["Approvals", "Append-only decision/audit records."], ["Attachments", "File metadata and local storage path."]])

page_break(doc); title(doc, "Chapter 3 — Implementation")
title(doc, "3.1 Technology Stack", 2)
table(doc, ["Technology", "Use"], [["Java 17", "Core application language and business logic."], ["JavaFX 17 / FXML / CSS", "Desktop UI, layouts and styling."], ["MySQL 8 and JDBC", "Relational persistence and parameterised SQL."], ["Maven", "Build, dependencies and test lifecycle."], ["jBCrypt", "Password verification."], ["JUnit 5", "Unit tests for services and file operations."]])
title(doc, "3.2 Authentication and Authorisation", 2); para(doc, "AuthService validates credentials and verifies BCrypt hashes. SessionContext holds the authenticated user. RequestService limits representatives to their society and faculty to societies assigned to them.")
title(doc, "3.3 Requests and Approval Transactions", 2); para(doc, "RequestService validates categories, titles, descriptions and time ordering. ApprovalService verifies each workflow stage, records the decision and changes status inside one JDBC transaction. It rolls back both changes if a failure occurs.")
title(doc, "3.4 Collections, File I/O and Exceptions", 2); para(doc, "DashboardService uses HashMap, ArrayList, LinkedList, Iterator and Comparator; ApprovalService uses HashSet for deduplication. AttachmentService uses buffered byte streams. BackupService serializes request lists and writes text summaries. Custom exceptions represent validation, unauthorised actions, missing resources and database failures.")

page_break(doc); title(doc, "Chapter 4 — Results and Verification")
para(doc, "Verification note: Diagram exports, report generation and the JUnit suite were completed: 19 tests passed with zero failures or errors. Live end-to-end execution and screenshots require a running MySQL server, valid local credentials and a GUI display. No evidence has been fabricated.")
table(doc, ["Scenario", "Expected Result", "Current Status"], [["Automated JUnit suite", "Authentication, requests, approvals, backups and attachments tested.", "Passed: 19 tests, 0 failures/errors"], ["Invalid login", "Error message and no session.", "Pending live verification"], ["All four role logins", "Correct role dashboard.", "Pending live verification"], ["Create request + attachment", "Request, metadata and file saved.", "Pending live verification"], ["Backup export", "Serialized backup and summary generated.", "Pending live verification"], ["Sequential approval", "Final status APPROVED.", "Pending live verification"], ["Rejection with remarks", "REJECTED; no later approval.", "Pending live verification"]])
title(doc, "Required Screenshot Evidence", 2)
for item in ["Login screen and invalid-password message.", "Representative dashboard and completed request form with attachment.", "Faculty, DOSA and Associate Dean approval queues.", "Request details screen showing approval history and activity timeline.", "Backup-export confirmation and rejection-with-remarks result."]:
    doc.add_paragraph(item, style="List Bullet")
para(doc, "Save genuine captures in reports/screenshots/ and insert them into this chapter after execution.")

page_break(doc); title(doc, "Chapter 5 — Conclusion")
para(doc, "CPMS provides a controlled, auditable solution for campus permission handling. Its UI, service, DAO and database layers have clear responsibilities. The sequential workflow prevents skipped institutional review stages, while approvals and attachments make outcomes traceable. The remaining deployment task is live execution against a configured MySQL instance followed by insertion of the genuine screenshots.")
title(doc, "References")
for item in ["Oracle Java Platform, Standard Edition documentation.", "OpenJFX JavaFX documentation.", "MySQL 8.0 Reference Manual.", "Oracle JDBC API documentation.", "Apache Maven documentation.", "jBCrypt project documentation."]:
    doc.add_paragraph(item, style="List Number")

doc.save(OUT)
print(OUT)
