"""Build the capstone project PDF report."""

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "report.pdf"
ACCENT = colors.HexColor("#4054B2")


def build_report() -> None:
    styles = getSampleStyleSheet()
    styles.add(
        ParagraphStyle(
            name="CoverTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=26,
            leading=32,
            textColor=ACCENT,
            alignment=TA_CENTER,
            spaceAfter=12,
        )
    )
    styles.add(
        ParagraphStyle(
            name="Section",
            parent=styles["Heading2"],
            textColor=ACCENT,
            spaceBefore=12,
            spaceAfter=6,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SmallBody",
            parent=styles["BodyText"],
            fontSize=9,
            leading=13,
            spaceAfter=5,
        )
    )
    document = SimpleDocTemplate(
        str(OUTPUT),
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=18 * mm,
        bottomMargin=18 * mm,
        title="Outlook Mail RAG Reply Assistant",
        author="Capstone Project",
    )
    story = [
        Spacer(1, 35 * mm),
        Paragraph("OUTLOOK MAIL", styles["CoverTitle"]),
        Paragraph("RAG Reply Assistant", styles["CoverTitle"]),
        Spacer(1, 8 * mm),
        Paragraph(
            "AI for Content Generation &mdash; Mail-thread search, chronological "
            "assembly, and a concise reply-ready brief",
            styles["Heading2"],
        ),
        Spacer(1, 10 * mm),
        Paragraph(
            "A capstone implementation using Microsoft Graph, MSAL, LangChain, "
            "FAISS vector retrieval, OpenAI embeddings, and a Streamlit deployment UI.",
            styles["BodyText"],
        ),
        Spacer(1, 45 * mm),
        Paragraph("Project report", styles["Heading3"]),
        Paragraph("Deliverables: project.ipynb, app.py, requirements.txt, README.md, report.pdf, and ZIP archive.", styles["SmallBody"]),
        PageBreak(),
        Paragraph("1. Problem and objectives", styles["Section"]),
        Paragraph(
            "People need to find a topic in a busy Outlook mailbox, understand the "
            "complete exchange, and prepare a reply without manually reconstructing "
            "the thread. This project searches matching mail, groups it by Outlook "
            "conversation, orders messages by received time, and generates a concise "
            "source-grounded reply brief.",
            styles["BodyText"],
        ),
        Paragraph("2. System architecture", styles["Section"]),
    ]

    architecture_rows = [
        ["Stage", "Implementation"],
        ["Authentication", "MSAL public-client device-code sign-in; delegated Microsoft Graph Mail.Read."],
        ["Keyword search", "Microsoft Graph /me/messages with $search and paginated results (capped at 200)."],
        ["Thread assembly", "Group matching messages by conversationId; order oldest to newest by receivedDateTime."],
        ["RAG retrieval", "LangChain Documents with sender/date/subject metadata; OpenAI embeddings; per-thread FAISS index."],
        ["Summary", "Chronological map-reduce coverage of every message plus semantically retrieved source emails."],
        ["Deployment", "Streamlit UI with conversation selector, chronological review, source list, and consent gate."],
    ]
    architecture_rows = [
        [Paragraph(str(cell), styles["SmallBody"]) for cell in row]
        for row in architecture_rows
    ]
    table = Table(architecture_rows, colWidths=[36 * mm, 130 * mm], repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), ACCENT),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("LEADING", (0, 0), (-1, -1), 11),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD0DD")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F4FA")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.extend(
        [
            table,
            Paragraph("3. RAG and summarization flow", styles["Section"]),
            Paragraph(
                "Each email becomes a LangChain document with a stable mail number, "
                "timestamp, sender, subject, and clipped body text. The application "
                "builds a FAISS index for the selected conversation and retrieves "
                "the messages most relevant to the search keyword. For coverage of "
                "the full chain, all chronological messages are also summarized in "
                "bounded batches; a final synthesis combines those summaries with "
                "the retrieved source emails. The brief includes thread summary, "
                "latest status, open questions/actions, and reply guidance, with "
                "source/date citations where available.",
                styles["BodyText"],
            ),
            Paragraph("4. Privacy, security, and limitations", styles["Section"]),
            Paragraph(
                "Authentication uses delegated Mail.Read through device-code flow; "
                "the project contains no client secret. Access tokens stay in the "
                "active Streamlit session and mailbox results are not persisted. "
                "Before summary generation, the user must acknowledge that selected "
                "mail is sent to OpenAI for embeddings and text generation. Review "
                "organizational policy and provider data terms before use. Mail text "
                "is treated as untrusted input in the LLM prompt. The app does not "
                "send email, analyze attachments, or guarantee that generated "
                "summaries are correct. Verify citations and every suggested action "
                "against Outlook before replying.",
                styles["BodyText"],
            ),
            Paragraph("5. Setup and deployment", styles["Section"]),
            Paragraph(
                "Install dependencies from requirements.txt, copy .env.example to "
                ".env, configure the Entra application client ID/tenant and OpenAI "
                "API key, then run <font name='Courier'>streamlit run app.py</font>. "
                "The Entra registration must allow public-client device-code flow "
                "and have delegated Mail.Read consent. See README.md for notebook "
                "and environment setup.",
                styles["BodyText"],
            ),
            Paragraph("6. Validation plan", styles["Section"]),
            Paragraph(
                "Before production use, verify sign-in and consent in the target "
                "tenant; test empty, single-message, and multi-page Graph searches; "
                "confirm tied and missing timestamps remain stable; compare thread "
                "order with Outlook; and manually validate summary facts and "
                "citations against the source messages. No mailbox credentials are "
                "included in this capstone archive.",
                styles["BodyText"],
            ),
        ]
    )

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawString(20 * mm, 10 * mm, "Outlook Mail RAG Reply Assistant")
        canvas.drawRightString(A4[0] - 20 * mm, 10 * mm, f"Page {doc.page}")
        canvas.restoreState()

    document.build(story, onFirstPage=footer, onLaterPages=footer)


if __name__ == "__main__":
    build_report()
    print(f"Created {OUTPUT}")
