const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
        ShadingType, PageNumber, LevelFormat } = require('docx');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };

// Table width for US Letter with 1" margins = 9360 DXA
const TABLE_WIDTH = 9360;
const COL_WIDTHS = {
    five: [1600, 1400, 2200, 1400, 2760],
    three: [2400, 4560, 2400],
    two: [3120, 6240],
};

function headerCell(text, width) {
    return new TableCell({
        borders,
        width: { size: width, type: WidthType.DXA },
        shading: { fill: "1B3A5C", type: ShadingType.CLEAR },
        margins: cellMargins,
        verticalAlign: "center",
        children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", font: "Arial", size: 20 })] })],
    });
}

function cell(content, width, opts = {}) {
    const children = Array.isArray(content) ? content : [
        new Paragraph({ children: [new TextRun({ text: content, font: "Arial", size: 20, ...(opts.bold ? { bold: true } : {}), ...(opts.color ? { color: opts.color } : {}) })] })
    ];
    return new TableCell({
        borders,
        width: { size: width, type: WidthType.DXA },
        shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
        margins: cellMargins,
        children,
    });
}

function bulletList(items) {
    return items.map(item =>
        new Paragraph({
            numbering: { reference: "bullets", level: 0 },
            children: [new TextRun({ text: item, font: "Arial", size: 20 })],
        })
    );
}

function heading(text, level = HeadingLevel.HEADING_1) {
    return new Paragraph({ heading: level, children: [new TextRun({ text, font: "Arial" })] });
}

function para(text, opts = {}) {
    return new Paragraph({
        spacing: opts.spacing,
        children: [new TextRun({ text, font: "Arial", size: 22, ...opts })],
    });
}

// ── Data ──────────────────────────────────────────────────

const automaticFlows = [
    {
        flow: "Email Triage",
        source: "triage_engine.py\n_call_copilot_triage()",
        dataSent: [
            "Sender display name",
            "Sender email address (full domain)",
            "Email subject line",
            "Body preview (first 500 chars)",
            "Meeting type flags",
            "Past action history (sender names, subjects, folder paths)",
        ],
        eupiiRisk: "HIGH",
        eupiiDetail: "Customer names, customer email addresses (e.g., john@contoso.com), subject lines referencing customer environments or issues",
    },
    {
        flow: "Today → Action Detection",
        source: "triage_engine.py\n_detect_action_needed_sync()",
        dataSent: [
            "Sender display name",
            "Sender email address",
            "Email subject line",
            "Body preview (first 300 chars)",
        ],
        eupiiRisk: "HIGH",
        eupiiDetail: "Same as Email Triage — customer sender info and subjects",
    },
    {
        flow: "Today → Meeting Prep",
        source: "triage_engine.py\n_generate_meeting_prep_sync()",
        dataSent: [
            "Meeting subject",
            "Organizer name",
            "Required attendees list",
            "Meeting location",
            "Related email senders and subjects (up to 5)",
        ],
        eupiiRisk: "HIGH",
        eupiiDetail: "Customer names in attendees list, customer company names in meeting subjects (e.g., \"Contoso — Intune Working Session\")",
    },
    {
        flow: "Today → Top Priorities",
        source: "triage_engine.py\n_generate_top_priorities_sync()",
        dataSent: [
            "Next workday meeting subjects",
            "Meeting attendees and organizers",
            "Action-needed email senders and subjects",
            "Flagged item subjects",
        ],
        eupiiRisk: "HIGH",
        eupiiDetail: "Customer names from meeting attendees, customer references in email subjects and flagged items",
    },
];

const userInitiatedFlows = [
    {
        flow: "Teams → AI Compose",
        source: "teams_router.py\n_compose_message_sync()",
        dataSent: [
            "Recipient display name",
            "User's compose instruction (freeform text)",
        ],
        eupiiRisk: "MEDIUM",
        eupiiDetail: "Recipient name only — but user may type customer details in the instruction",
    },
    {
        flow: "CXE Request Analyzer\n(CRM tile → Analyze button)",
        source: "app.js analyzeCrmRequest()\n→ skills_router.py launch_skill()",
        dataSent: [
            "Customer company name",
            "Request title",
            "Requestor name",
            "Request description (full text)",
            "Region, license type, deploy intent",
            "CRM URL",
        ],
        eupiiRisk: "HIGH",
        eupiiDetail: "Full customer engagement details — company name, requestor name, description of customer's environment and issues",
    },
];

const skillFlows = [
    {
        skill: "Customer Meeting Prep",
        input: "Customer tenant ID or name",
        eupiiRisk: "HIGH",
        detail: "User provides customer name/ID. Skill then queries usage data, calendar, Seismic — all customer-specific.",
    },
    {
        skill: "Insight Report Reviewer",
        input: "File path to .docx Insight Report",
        eupiiRisk: "HIGH",
        detail: "Insight Reports are about specific customers — contain customer name, environment details, deployment data, issues.",
    },
    {
        skill: "MBR Generator",
        input: "Timeframe (e.g., June 2026)",
        eupiiRisk: "MEDIUM",
        detail: "Pulls data from Outlook/Teams/CRM. Generated MBR may reference customer interactions and names.",
    },
    {
        skill: "Extract FRs from Meeting Transcript",
        input: "File path to transcript .docx",
        eupiiRisk: "HIGH",
        detail: "Meeting transcripts contain participant names (potentially customer attendees) and discussion content about customer environments.",
    },
    {
        skill: "Blog Reviewer",
        input: "File path to blog post",
        eupiiRisk: "LOW",
        detail: "Blog posts are public-facing content. Unlikely to contain customer EUPII unless referencing customer case studies.",
    },
    {
        skill: "Blog from Transcript",
        input: "File path to transcript",
        eupiiRisk: "LOW",
        detail: "Source transcript may reference customers, but blog output is sanitized for public consumption.",
    },
    {
        skill: "Deck Reviewer",
        input: "File path to .pptx",
        eupiiRisk: "LOW",
        detail: "Presentations rarely contain customer EUPII. Possible if deck includes customer-specific case studies or account data, but unlikely for typical review workflows.",
    },
    {
        skill: "Community Q&A Responder",
        input: "Tech Community or Learn page URL",
        eupiiRisk: "LOW",
        detail: "Public community content. User names on public forums are not EUPII.",
    },
    {
        skill: "Office Hours Analyzer",
        input: "Event listing URL",
        eupiiRisk: "LOW",
        detail: "Public event data. No customer EUPII expected.",
    },
    {
        skill: "Intune Blog Monitor",
        input: "None (auto-checks blogs)",
        eupiiRisk: "NONE",
        detail: "Reads public Tech Community blog RSS. No customer data involved.",
    },
];

// ── Build Document ────────────────────────────────────────

const doc = new Document({
    numbering: {
        config: [{
            reference: "bullets",
            levels: [{
                level: 0, format: LevelFormat.BULLET, text: "\u2022",
                alignment: AlignmentType.LEFT,
                style: { paragraph: { indent: { left: 720, hanging: 360 } } },
            }],
        }],
    },
    styles: {
        default: { document: { run: { font: "Arial", size: 22 } } },
        paragraphStyles: [
            { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
                run: { size: 32, bold: true, font: "Arial", color: "1B3A5C" },
                paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
            { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
                run: { size: 26, bold: true, font: "Arial", color: "2E75B6" },
                paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
            { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
                run: { size: 24, bold: true, font: "Arial", color: "404040" },
                paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 2 } },
        ],
    },
    sections: [{
        properties: {
            page: {
                size: { width: 12240, height: 15840 },
                margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
            },
        },
        headers: {
            default: new Header({
                children: [new Paragraph({
                    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6", space: 1 } },
                    children: [new TextRun({ text: "Daily Hub — EUPII Data Flow Inventory", font: "Arial", size: 18, color: "888888" })],
                })],
            }),
        },
        footers: {
            default: new Footer({
                children: [new Paragraph({
                    alignment: AlignmentType.CENTER,
                    border: { top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 } },
                    children: [
                        new TextRun({ text: "MICROSOFT INTERNAL — ", font: "Arial", size: 16, color: "888888", bold: true }),
                        new TextRun({ text: "Page ", font: "Arial", size: 16, color: "888888" }),
                        new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: "888888" }),
                    ],
                })],
            }),
        },
        children: [
            // Title
            new Paragraph({
                spacing: { after: 100 },
                children: [new TextRun({ text: "Daily Hub", font: "Arial", size: 44, bold: true, color: "1B3A5C" })],
            }),
            new Paragraph({
                spacing: { after: 60 },
                children: [new TextRun({ text: "EUPII Data Flow Inventory", font: "Arial", size: 32, color: "2E75B6" })],
            }),
            new Paragraph({
                spacing: { after: 400 },
                border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6", space: 8 } },
                children: [new TextRun({ text: `Generated: ${new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' })}`, font: "Arial", size: 20, color: "888888" })],
            }),

            // Overview
            heading("1. Overview"),
            para("Daily Hub is a FastAPI + JavaScript desktop dashboard that unifies Outlook, Teams, CRM, and Copilot CLI skills. Several features send data to GitHub Copilot CLI (copilot.exe) for AI-powered analysis. Copilot CLI routes requests through GitHub Copilot's API, which runs on Microsoft enterprise infrastructure with enterprise data protection (no data retention, no model training)."),
            new Paragraph({ spacing: { after: 80 }, children: [] }),
            para("This document inventories all data flows where End User Personally Identifiable Information (EUPII) — specifically non-Microsoft customer data — may be sent to the Copilot service."),
            new Paragraph({ spacing: { after: 200 }, children: [] }),

            // Definitions
            heading("2. Definitions"),
            new Table({
                width: { size: TABLE_WIDTH, type: WidthType.DXA },
                columnWidths: COL_WIDTHS.two,
                rows: [
                    new TableRow({ children: [headerCell("Term", COL_WIDTHS.two[0]), headerCell("Definition", COL_WIDTHS.two[1])] }),
                    new TableRow({ children: [
                        cell("EUPII", COL_WIDTHS.two[0], { bold: true }),
                        cell("End User Personally Identifiable Information — data that identifies or could identify a specific individual", COL_WIDTHS.two[1]),
                    ]}),
                    new TableRow({ children: [
                        cell("Customer EUPII", COL_WIDTHS.two[0], { bold: true }),
                        cell("EUPII belonging to non-Microsoft customers (external domains). This is the primary concern of this document.", COL_WIDTHS.two[1]),
                    ]}),
                    new TableRow({ children: [
                        cell("Copilot CLI", COL_WIDTHS.two[0], { bold: true }),
                        cell("GitHub Copilot CLI (copilot.exe) — subprocess launched by Daily Hub. Sends prompts to GitHub Copilot API (Claude/GPT backend) under Microsoft enterprise license.", COL_WIDTHS.two[1]),
                    ]}),
                    new TableRow({ children: [
                        cell("Automatic flow", COL_WIDTHS.two[0], { bold: true }),
                        cell("Data sent to Copilot without explicit user action (triggered by polling or page load).", COL_WIDTHS.two[1]),
                    ]}),
                    new TableRow({ children: [
                        cell("User-initiated flow", COL_WIDTHS.two[0], { bold: true }),
                        cell("Data sent only when user explicitly clicks a button or launches a skill.", COL_WIDTHS.two[1]),
                    ]}),
                ],
            }),
            new Paragraph({ spacing: { after: 200 }, children: [] }),

            // Section 3: Automatic Flows
            heading("3. Automatic Flows (No User Action Required)"),
            para("These flows send data to Copilot CLI automatically as part of Daily Hub's background processing. The user does not explicitly choose to send this data."),
            new Paragraph({ spacing: { after: 120 }, children: [] }),

            ...automaticFlows.flatMap(f => [
                heading(f.flow, HeadingLevel.HEADING_3),
                new Paragraph({ spacing: { after: 60 }, children: [
                    new TextRun({ text: "Source: ", font: "Arial", size: 20, bold: true, color: "666666" }),
                    new TextRun({ text: f.source, font: "Arial", size: 20, color: "666666" }),
                ]}),
                new Paragraph({ spacing: { after: 60 }, children: [
                    new TextRun({ text: "Customer EUPII Risk: ", font: "Arial", size: 20, bold: true }),
                    new TextRun({ text: f.eupiiRisk, font: "Arial", size: 20, bold: true, color: f.eupiiRisk === "HIGH" ? "C42444" : f.eupiiRisk === "MEDIUM" ? "D97706" : "16A34A" }),
                ]}),
                new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Data sent to Copilot:", font: "Arial", size: 20, bold: true })] }),
                ...bulletList(f.dataSent),
                new Paragraph({ spacing: { after: 40, before: 80 }, children: [new TextRun({ text: "Customer EUPII exposure:", font: "Arial", size: 20, bold: true })] }),
                para(f.eupiiDetail),
                new Paragraph({ spacing: { after: 160 }, children: [] }),
            ]),

            // Section 4: User-Initiated Flows (Built-in)
            heading("4. User-Initiated Flows (Built-in Features)"),
            para("These flows send data to Copilot CLI only when the user explicitly triggers an action (clicking a button, launching a skill)."),
            new Paragraph({ spacing: { after: 120 }, children: [] }),

            ...userInitiatedFlows.flatMap(f => [
                heading(f.flow, HeadingLevel.HEADING_3),
                new Paragraph({ spacing: { after: 60 }, children: [
                    new TextRun({ text: "Source: ", font: "Arial", size: 20, bold: true, color: "666666" }),
                    new TextRun({ text: f.source, font: "Arial", size: 20, color: "666666" }),
                ]}),
                new Paragraph({ spacing: { after: 60 }, children: [
                    new TextRun({ text: "Customer EUPII Risk: ", font: "Arial", size: 20, bold: true }),
                    new TextRun({ text: f.eupiiRisk, font: "Arial", size: 20, bold: true, color: f.eupiiRisk === "HIGH" ? "C42444" : f.eupiiRisk === "MEDIUM" ? "D97706" : "16A34A" }),
                ]}),
                new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "Data sent to Copilot:", font: "Arial", size: 20, bold: true })] }),
                ...bulletList(f.dataSent),
                new Paragraph({ spacing: { after: 40, before: 80 }, children: [new TextRun({ text: "Customer EUPII exposure:", font: "Arial", size: 20, bold: true })] }),
                para(f.eupiiDetail),
                new Paragraph({ spacing: { after: 160 }, children: [] }),
            ]),

            // Section 5: Skills (Launched from Daily Hub UI)
            heading("5. Skills (Launched from Daily Hub Interface)"),
            para("Skills are Copilot CLI skills launched via the Skills tile in Daily Hub. Each opens a new terminal window running copilot.exe with a skill invocation prompt. The user provides input (file path, URL, or context) through the tile's text field. The skill itself may then read files, query APIs, or access other data sources within its Copilot CLI session."),
            new Paragraph({ spacing: { after: 120 }, children: [] }),

            new Table({
                width: { size: TABLE_WIDTH, type: WidthType.DXA },
                columnWidths: [2000, 1800, 1000, 4560],
                rows: [
                    new TableRow({ children: [
                        headerCell("Skill", 2000),
                        headerCell("User Input", 1800),
                        headerCell("Risk", 1000),
                        headerCell("Customer EUPII Details", 4560),
                    ]}),
                    ...skillFlows.map(s => new TableRow({ children: [
                        cell(s.skill, 2000, { bold: true }),
                        cell(s.input, 1800),
                        cell(s.eupiiRisk, 1000, {
                            bold: true,
                            color: s.eupiiRisk === "HIGH" ? "C42444" : s.eupiiRisk === "MEDIUM" ? "D97706" : s.eupiiRisk === "NONE" ? "888888" : "16A34A",
                        }),
                        cell(s.detail, 4560),
                    ]})),
                ],
            }),
            new Paragraph({ spacing: { after: 200 }, children: [] }),

            // Section 6: Summary
            heading("6. Risk Summary"),
            new Table({
                width: { size: TABLE_WIDTH, type: WidthType.DXA },
                columnWidths: COL_WIDTHS.three,
                rows: [
                    new TableRow({ children: [
                        headerCell("Risk Level", COL_WIDTHS.three[0]),
                        headerCell("Flows", COL_WIDTHS.three[1]),
                        headerCell("Trigger", COL_WIDTHS.three[2]),
                    ]}),
                    new TableRow({ children: [
                        cell("HIGH", COL_WIDTHS.three[0], { bold: true, color: "C42444" }),
                        cell([
                            new Paragraph({ children: [new TextRun({ text: "Email Triage, Action Detection, Meeting Prep, Top Priorities", font: "Arial", size: 20 })] }),
                            new Paragraph({ spacing: { before: 40 }, children: [new TextRun({ text: "CXE Request Analyzer", font: "Arial", size: 20 })] }),
                            new Paragraph({ spacing: { before: 40 }, children: [new TextRun({ text: "Customer Meeting Prep, Insight Report Reviewer, Extract FRs from Transcript", font: "Arial", size: 20 })] }),
                        ], COL_WIDTHS.three[1]),
                        cell([
                            new Paragraph({ children: [new TextRun({ text: "Automatic", font: "Arial", size: 20, bold: true, color: "C42444" })] }),
                            new Paragraph({ spacing: { before: 40 }, children: [new TextRun({ text: "User-initiated", font: "Arial", size: 20 })] }),
                            new Paragraph({ spacing: { before: 40 }, children: [new TextRun({ text: "User-initiated", font: "Arial", size: 20 })] }),
                        ], COL_WIDTHS.three[2]),
                    ]}),
                    new TableRow({ children: [
                        cell("MEDIUM", COL_WIDTHS.three[0], { bold: true, color: "D97706" }),
                        cell("Teams AI Compose, MBR Generator", COL_WIDTHS.three[1]),
                        cell("User-initiated", COL_WIDTHS.three[2]),
                    ]}),
                    new TableRow({ children: [
                        cell("LOW", COL_WIDTHS.three[0], { bold: true, color: "16A34A" }),
                        cell("Blog Reviewer, Blog from Transcript, Deck Reviewer, Community Q&A, Office Hours Analyzer", COL_WIDTHS.three[1]),
                        cell("User-initiated", COL_WIDTHS.three[2]),
                    ]}),
                    new TableRow({ children: [
                        cell("NONE", COL_WIDTHS.three[0], { color: "888888" }),
                        cell("Intune Blog Monitor", COL_WIDTHS.three[1]),
                        cell("User-initiated", COL_WIDTHS.three[2]),
                    ]}),
                ],
            }),
            new Paragraph({ spacing: { after: 200 }, children: [] }),

            // Section 7: Mitigations
            heading("7. Current Mitigations"),
            ...bulletList([
                "All Copilot CLI calls run under Microsoft enterprise GitHub license with enterprise data protection (no data retention, no model training).",
                "Copilot CLI runs as a local subprocess — data is sent over HTTPS to GitHub Copilot API, which operates within Microsoft's compliance boundary.",
                "Ephemeral Copilot sessions created by headless -p calls are automatically cleaned up after use.",
                "Skills are launched interactively — the user sees the full Copilot CLI session and can review what is sent.",
                "Email body previews are truncated (300-500 chars) to limit exposure.",
            ]),
            new Paragraph({ spacing: { after: 200 }, children: [] }),

            // Section 8: Potential Mitigations
            heading("8. Potential Future Mitigations"),
            ...bulletList([
                "Strip or hash non-Microsoft email domains before sending to Copilot (reduces triage accuracy for sender-based patterns).",
                "Replace customer names in meeting subjects/attendees with anonymized tokens (e.g., \"Customer-A\") and map back locally.",
                "Add opt-in/opt-out toggle for automatic AI flows (triage, action detection, meeting prep).",
                "Add a data review modal showing what will be sent before each AI call.",
                "Implement local-only triage using pattern matching (no AI) as a fallback mode.",
            ]),
        ],
    }],
});

Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync("C:\\Users\\jolurie\\Desktop\\agent-hub\\docs\\EUPII-Data-Flows.docx", buffer);
    console.log("Created EUPII-Data-Flows.docx");
});
