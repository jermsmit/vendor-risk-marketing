const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Jermal Smith";
pres.title = "Vendor Risk Assessment";

// ── PALETTE ────────────────────────────────────────
const INK      = "0f1621";
const INK_MID  = "3d4a5c";
const INK_SOFT = "6b7a91";
const TEAL     = "0a7ea4";
const TEAL_DK  = "075f7c";
const TEAL_PL  = "e8f5fa";
const WHITE    = "FFFFFF";
const PAGE     = "f7f8fb";
const RULE     = "dde3ec";
const CRIT     = "c0392b";
const HIGH     = "d35400";
const MED      = "b7950b";
const LOW      = "1a7a4a";

// ── HELPERS ────────────────────────────────────────
const makeShadow = () => ({
  type: "outer", blur: 14, offset: 4, angle: 135, color: "000000", opacity: 0.09
});

// ══════════════════════════════════════════════════
// SLIDE 1 — TITLE
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: INK };

  // Teal accent left bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.22, h: 5.625, fill: { color: TEAL }, line: { color: TEAL }
  });

  // Subtle grid pattern — horizontal rules
  for (let i = 0; i < 8; i++) {
    s.addShape(pres.shapes.LINE, {
      x: 0.4, y: 0.7 + i * 0.65, w: 9.2, h: 0,
      line: { color: "1e2d3f", width: 0.5 }
    });
  }

  // Tag
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.55, y: 1.2, w: 2.2, h: 0.32,
    fill: { color: TEAL, transparency: 80 }, line: { color: TEAL, width: 0.75 }
  });
  s.addText("SELF-HOSTED  |  OPEN SOURCE", {
    x: 0.55, y: 1.2, w: 2.2, h: 0.32, margin: 0,
    fontSize: 7, fontFace: "Calibri", color: "7fd4ed",
    align: "center", valign: "middle", bold: true, charSpacing: 3
  });

  // Main title
  s.addText("Vendor Risk Assessment", {
    x: 0.55, y: 1.7, w: 8.5, h: 1.4,
    fontSize: 46, fontFace: "Georgia", color: WHITE,
    bold: true, align: "left", valign: "middle"
  });

  // Subtitle
  s.addText("A production-grade application for managing third-party vendor risk.\nDeploy on your own infrastructure. Own your data.", {
    x: 0.55, y: 3.15, w: 7, h: 0.85,
    fontSize: 14, fontFace: "Calibri", color: "8eaec4",
    align: "left", valign: "top"
  });

  // CTA block
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.55, y: 4.3, w: 3.8, h: 0.7,
    fill: { color: TEAL }, line: { color: TEAL }
  });
  s.addText("vrisks-demo.jermsmit.com  →", {
    x: 0.55, y: 4.3, w: 3.8, h: 0.7, margin: 0,
    fontSize: 12, fontFace: "Calibri", color: WHITE,
    bold: true, align: "center", valign: "middle"
  });

  // Presenter
  s.addText("Jermal Smith  |  calendly.com/jermalsmith", {
    x: 0.55, y: 5.15, w: 6, h: 0.3,
    fontSize: 9, fontFace: "Calibri", color: INK_SOFT,
    align: "left"
  });
}

// ══════════════════════════════════════════════════
// SLIDE 2 — THE PROBLEM
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: WHITE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("THE PROBLEM", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL,
    bold: true, charSpacing: 4
  });
  s.addText("Most organizations manage vendor risk in spreadsheets.", {
    x: 0.55, y: 0.6, w: 8.5, h: 0.7,
    fontSize: 30, fontFace: "Georgia", color: INK,
    bold: true
  });

  const problems = [
    ["No audit trail", "When a vendor's risk status changes, there is no record of who changed it, when, or why."],
    ["Documents go missing", "Certificates, contracts, and assessments scattered across drives with no expiry tracking."],
    ["Reviews slip through", "Without a structured schedule, overdue assessments go unnoticed until an incident."],
    ["Inconsistent scoring", "Different people assess the same vendor differently, making portfolio comparisons meaningless."],
  ];

  problems.forEach(([title, desc], i) => {
    const x = i < 2 ? 0.5 : 5.25;
    const y = i % 2 === 0 ? 1.55 : 3.1;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 4.5, h: 1.35,
      fill: { color: PAGE }, line: { color: RULE, width: 0.75 },
      shadow: makeShadow()
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.07, h: 1.35,
      fill: { color: TEAL }, line: { color: TEAL }
    });
    s.addText(title, {
      x: x + 0.2, y: y + 0.15, w: 4.1, h: 0.28,
      fontSize: 11, fontFace: "Calibri", color: INK,
      bold: true
    });
    s.addText(desc, {
      x: x + 0.2, y: y + 0.44, w: 4.1, h: 0.75,
      fontSize: 9.5, fontFace: "Calibri", color: INK_MID,
      wrap: true
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 3 — THE SOLUTION
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: INK };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("THE SOLUTION", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL,
    bold: true, charSpacing: 4
  });
  s.addText("Vendor Risk Assessment", {
    x: 0.55, y: 0.6, w: 9, h: 0.75,
    fontSize: 36, fontFace: "Georgia", color: WHITE, bold: true
  });
  s.addText("A structured, self-hosted application that replaces the spreadsheet entirely.", {
    x: 0.55, y: 1.35, w: 9, h: 0.4,
    fontSize: 13, fontFace: "Calibri", color: "8eaec4"
  });

  const pillars = [
    ["Structured scoring", "Five weighted domains produce a composite score and risk tier for every vendor."],
    ["Full history", "Every scoring event is preserved. Trend charts show how risk is moving over time."],
    ["Configurable", "Domain weights, tier thresholds, and due diligence questions are all admin-controlled."],
    ["Audit ready", "Every write operation is logged with user, timestamp, entity, and IP address."],
    ["Self-hosted", "Runs on your own infrastructure. No SaaS subscription. No data leaves your environment."],
    ["Easy to deploy", "A single installer script handles Node.js, PostgreSQL, and systemd on Ubuntu."],
  ];

  pillars.forEach(([title, desc], i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.5 + col * 3.15;
    const y = 1.95 + row * 1.55;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 2.95, h: 1.35,
      fill: { color: "172232" }, line: { color: "243447", width: 0.75 }
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 2.95, h: 0.06, fill: { color: TEAL }, line: { color: TEAL }
    });
    s.addText(title, {
      x: x + 0.15, y: y + 0.18, w: 2.65, h: 0.3,
      fontSize: 10.5, fontFace: "Calibri", color: WHITE, bold: true
    });
    s.addText(desc, {
      x: x + 0.15, y: y + 0.5, w: 2.65, h: 0.72,
      fontSize: 9, fontFace: "Calibri", color: "7a9ab5", wrap: true
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 4 — RISK SCORING MODEL
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: WHITE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("RISK SCORING", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("Five domains. One composite score.", {
    x: 0.55, y: 0.6, w: 9, h: 0.6,
    fontSize: 30, fontFace: "Georgia", color: INK, bold: true
  });

  // Domain bars
  const domains = [
    ["Cybersecurity",          30, TEAL],
    ["Compliance & Legal",     25, "1a7a9a"],
    ["Operational Resilience", 20, "2196a6"],
    ["Financial Stability",    15, "36b0b8"],
    ["Reputation & ESG",       10, "4dcac6"],
  ];

  domains.forEach(([label, pct, color], i) => {
    const y = 1.42 + i * 0.62;
    s.addText(label, {
      x: 0.55, y, w: 2.6, h: 0.35,
      fontSize: 10, fontFace: "Calibri", color: INK_MID, valign: "middle"
    });
    s.addText(`${pct}%`, {
      x: 3.2, y, w: 0.5, h: 0.35,
      fontSize: 10, fontFace: "Calibri", color: INK, bold: true, valign: "middle"
    });
    // Track
    s.addShape(pres.shapes.RECTANGLE, {
      x: 3.8, y: y + 0.08, w: 4.5, h: 0.2,
      fill: { color: "eef2f7" }, line: { color: "eef2f7" }
    });
    // Fill
    s.addShape(pres.shapes.RECTANGLE, {
      x: 3.8, y: y + 0.08, w: 4.5 * (pct / 100), h: 0.2,
      fill: { color }, line: { color }
    });
  });

  // Tier legend
  s.addText("RESULTING RISK TIERS", {
    x: 0.55, y: 4.6, w: 3.5, h: 0.25,
    fontSize: 7, fontFace: "Calibri", color: INK_SOFT, bold: true, charSpacing: 3
  });

  const tiers = [
    ["Critical", "4.0+", CRIT],
    ["High",     "3.0+", HIGH],
    ["Medium",   "2.0+", MED],
    ["Low",      "<2.0", LOW],
  ];
  tiers.forEach(([label, score, color], i) => {
    const x = 0.55 + i * 2.3;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.88, w: 2.1, h: 0.55,
      fill: { color: "f8fafc" }, line: { color: RULE, width: 0.75 }
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.88, w: 0.07, h: 0.55,
      fill: { color }, line: { color }
    });
    s.addText(label, {
      x: x + 0.18, y: 4.88, w: 1.1, h: 0.3,
      fontSize: 9.5, fontFace: "Calibri", color: INK, bold: true, valign: "bottom"
    });
    s.addText(score, {
      x: x + 0.18, y: 5.15, w: 1.1, h: 0.28,
      fontSize: 9, fontFace: "Calibri", color: INK_SOFT
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 5 — KEY FEATURES
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: PAGE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("CAPABILITIES", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("Everything in one place.", {
    x: 0.55, y: 0.58, w: 9, h: 0.55,
    fontSize: 28, fontFace: "Georgia", color: INK, bold: true
  });

  const features = [
    ["Vendor Register",   "Centralised catalog with auto-assigned IDs, contract dates, and status tracking."],
    ["Due Diligence",     "19 structured questions across 5 domains. Per-vendor response tracking with progress indicators."],
    ["Review Tracker",    "Scheduled reviews with overdue detection. Nothing slips through unnoticed."],
    ["Document Vault",    "File upload with expiry tracking. Documents expiring within 30 days are flagged automatically."],
    ["Bulk Import",       "Import existing vendor lists from XLSX or CSV. Row-level validation preview before committing."],
    ["Excel Export",      "One-click export of the full register with risk tiers and composite scores."],
    ["User Roles",        "Viewer, Editor, and Admin roles. SSO-ready with OAuth2 and SAML 2.0 support."],
    ["Immutable Audit",   "Every write is logged with user, timestamp, entity reference, and IP address."],
  ];

  features.forEach(([title, desc], i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 4.8;
    const y = 1.35 + row * 1.04;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 4.55, h: 0.92,
      fill: { color: WHITE }, line: { color: RULE, width: 0.75 },
      shadow: makeShadow()
    });
    s.addText(title, {
      x: x + 0.2, y: y + 0.1, w: 4.1, h: 0.3,
      fontSize: 10.5, fontFace: "Calibri", color: TEAL, bold: true
    });
    s.addText(desc, {
      x: x + 0.2, y: y + 0.4, w: 4.15, h: 0.46,
      fontSize: 9, fontFace: "Calibri", color: INK_MID, wrap: true
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 6 — DEPLOYMENT
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: WHITE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("DEPLOYMENT", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("Up and running in an afternoon.", {
    x: 0.55, y: 0.58, w: 9, h: 0.6,
    fontSize: 30, fontFace: "Georgia", color: INK, bold: true
  });

  // Steps
  const steps = [
    ["1", "Download", "Extract the release zip to your Ubuntu server."],
    ["2", "Install",  "Run the installer. Node.js, PostgreSQL, dependencies, and the systemd service are configured automatically."],
    ["3", "Configure","Set scoring weights, tier thresholds, and due diligence questions from the admin panel."],
    ["4", "Import",   "Bulk import your existing vendor list from XLSX or CSV with row-level validation."],
    ["5", "Operate",  "Score vendors, manage reviews, track documents. The dashboard surfaces what needs attention."],
  ];

  steps.forEach(([num, title, desc], i) => {
    const y = 1.38 + i * 0.82;
    // Number circle
    s.addShape(pres.shapes.OVAL, {
      x: 0.5, y: y + 0.05, w: 0.42, h: 0.42,
      fill: { color: TEAL }, line: { color: TEAL }
    });
    s.addText(num, {
      x: 0.5, y: y + 0.05, w: 0.42, h: 0.42, margin: 0,
      fontSize: 11, fontFace: "Calibri", color: WHITE, bold: true,
      align: "center", valign: "middle"
    });
    // Connector line (not on last item)
    if (i < steps.length - 1) {
      s.addShape(pres.shapes.LINE, {
        x: 0.705, y: y + 0.47, w: 0, h: 0.42,
        line: { color: RULE, width: 1.2 }
      });
    }
    s.addText(title, {
      x: 1.1, y, w: 3.5, h: 0.32,
      fontSize: 11, fontFace: "Calibri", color: INK, bold: true
    });
    s.addText(desc, {
      x: 1.1, y: y + 0.31, w: 3.7, h: 0.45,
      fontSize: 9, fontFace: "Calibri", color: INK_MID, wrap: true
    });
  });

  // Update mode callout
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.35, w: 4.2, h: 2.8,
    fill: { color: PAGE }, line: { color: RULE, width: 0.75 },
    shadow: makeShadow()
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.35, w: 4.2, h: 0.07,
    fill: { color: TEAL }, line: { color: TEAL }
  });
  s.addText("Update path", {
    x: 5.5, y: 1.5, w: 3.8, h: 0.32,
    fontSize: 12, fontFace: "Calibri", color: INK, bold: true
  });

  const updatePoints = [
    "The installer detects an existing install automatically and enters update mode.",
    "The database is backed up before any files are changed.",
    "New source files, dependencies, and migrations are applied.",
    "The service is restarted. All data is preserved.",
    "One command. No prompts. Safe to run on any release.",
  ];
  updatePoints.forEach((point, i) => {
    s.addText([
      { text: "+ ", options: { color: TEAL, bold: true } },
      { text: point, options: { color: INK_MID } }
    ], {
      x: 5.5, y: 1.95 + i * 0.42, w: 3.8, h: 0.38,
      fontSize: 9, fontFace: "Calibri", wrap: true
    });
  });

  // Helper commands
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 4.25, w: 4.2, h: 1.1,
    fill: { color: INK }, line: { color: INK }
  });
  s.addText([
    { text: "vr-status", options: { color: "7fd4ed" } },
    { text: "   vr-logs   ", options: { color: "8eaec4" } },
    { text: "vr-restart", options: { color: "7fd4ed" } },
    { text: "   vr-backup", options: { color: "8eaec4" } },
  ], {
    x: 5.5, y: 4.42, w: 3.8, h: 0.36,
    fontSize: 9.5, fontFace: "Consolas"
  });
  s.addText("Built-in helper commands for service management and backups.", {
    x: 5.5, y: 4.82, w: 3.8, h: 0.28,
    fontSize: 8.5, fontFace: "Calibri", color: INK_SOFT
  });
}

// ══════════════════════════════════════════════════
// SLIDE 7 — WHO IS IT FOR
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: PAGE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("WHO IS IT FOR", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("Who should use this?", {
    x: 0.55, y: 0.58, w: 9, h: 0.6,
    fontSize: 30, fontFace: "Georgia", color: INK, bold: true
  });

  const audiences = [
    ["IT Risk Teams", "Replace spreadsheet-based vendor assessments with a structured, auditable program. Produce defensible risk evidence for internal and external audits."],
    ["Security Operations", "Track vendor security posture across the portfolio. Score based on cybersecurity domain weight. Surface critical vendors requiring immediate attention."],
    ["Compliance Officers", "Maintain due diligence records, certification documents, and review histories in one place. Generate evidence packages from the audit log."],
    ["Procurement Teams", "Onboard new vendors through a consistent risk evaluation process. Import existing supplier lists and assign initial risk tiers before contracts are signed."],
  ];

  audiences.forEach(([title, desc], i) => {
    const x = i % 2 === 0 ? 0.5 : 5.25;
    const y = i < 2 ? 1.42 : 3.2;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 4.5, h: 1.6,
      fill: { color: WHITE }, line: { color: RULE, width: 0.75 },
      shadow: makeShadow()
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.07, h: 1.6,
      fill: { color: TEAL }, line: { color: TEAL }
    });
    s.addText(title, {
      x: x + 0.2, y: y + 0.15, w: 4.1, h: 0.32,
      fontSize: 11.5, fontFace: "Calibri", color: INK, bold: true
    });
    s.addText(desc, {
      x: x + 0.2, y: y + 0.5, w: 4.1, h: 0.95,
      fontSize: 9, fontFace: "Calibri", color: INK_MID, wrap: true
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 8 — TECH STACK
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: INK };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("TECHNOLOGY", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("Modern. Maintainable. No lock-in.", {
    x: 0.55, y: 0.58, w: 9, h: 0.6,
    fontSize: 30, fontFace: "Georgia", color: WHITE, bold: true
  });

  const stack = [
    ["Frontend",   "React 18, Vite, TanStack Query, Recharts, Tailwind CSS"],
    ["Backend",    "Node.js 20, Express, Prisma ORM"],
    ["Database",   "PostgreSQL 16"],
    ["Auth",       "JWT with rotating refresh tokens"],
    ["Runtime",    "tsx — TypeScript, no compile step required"],
    ["Service",    "systemd — starts automatically on boot"],
    ["Deployment", "Bare metal (Ubuntu) or Docker Compose"],
    ["Proxy",      "nginx-compatible, Nginx Proxy Manager ready"],
  ];

  stack.forEach(([label, value], i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 4.8;
    const y = 1.42 + row * 0.95;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 4.55, h: 0.78,
      fill: { color: "172232" }, line: { color: "243447", width: 0.75 }
    });
    s.addText(label.toUpperCase(), {
      x: x + 0.2, y: y + 0.1, w: 1.5, h: 0.25,
      fontSize: 7.5, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 2
    });
    s.addText(value, {
      x: x + 0.2, y: y + 0.38, w: 4.1, h: 0.32,
      fontSize: 10, fontFace: "Calibri", color: "c8d8e8"
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 9 — LIVE DEMO
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: WHITE };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: TEAL }, line: { color: TEAL }
  });

  s.addText("LIVE DEMO", {
    x: 0.55, y: 0.28, w: 8, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: TEAL, bold: true, charSpacing: 4
  });
  s.addText("See it running.", {
    x: 0.55, y: 0.6, w: 9, h: 0.6,
    fontSize: 32, fontFace: "Georgia", color: INK, bold: true
  });

  s.addText("The live demo is seeded with five vendors across all four risk tiers. Log in with the credentials below to explore the full application as an admin.", {
    x: 0.55, y: 1.35, w: 8.5, h: 0.55,
    fontSize: 11.5, fontFace: "Calibri", color: INK_MID, wrap: true
  });

  // Demo URL box
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 2.1, w: 9, h: 1.0,
    fill: { color: PAGE }, line: { color: RULE, width: 0.75 },
    shadow: makeShadow()
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 2.1, w: 0.07, h: 1.0,
    fill: { color: TEAL }, line: { color: TEAL }
  });
  s.addText("Demo URL", {
    x: 0.75, y: 2.18, w: 4, h: 0.28,
    fontSize: 8, fontFace: "Calibri", color: INK_SOFT, bold: true, charSpacing: 2
  });
  s.addText("vrisks-demo.jermsmit.com", {
    x: 0.75, y: 2.46, w: 8, h: 0.5,
    fontSize: 22, fontFace: "Georgia", color: TEAL, bold: true
  });

  // Seed data callout
  const tiers = [
    ["CloudCore Technologies",   "Critical", CRIT],
    ["NetGuard Cybersecurity",   "Critical", CRIT],
    ["SecureID Solutions",       "High",     HIGH],
    ["DataSync Analytics",       "Medium",   MED],
    ["PrintFlow Services",       "Low",      LOW],
  ];

  s.addText("SAMPLE VENDORS INCLUDED IN DEMO", {
    x: 0.55, y: 3.28, w: 8, h: 0.28,
    fontSize: 7.5, fontFace: "Calibri", color: INK_SOFT, bold: true, charSpacing: 3
  });

  tiers.forEach(([name, tier, color], i) => {
    const x = 0.5 + i * 1.85;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 3.62, w: 1.72, h: 1.65,
      fill: { color: "f8fafc" }, line: { color: RULE, width: 0.75 }
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 3.62, w: 1.72, h: 0.06, fill: { color }, line: { color }
    });
    s.addText(name, {
      x: x + 0.1, y: 3.72, w: 1.52, h: 0.75,
      fontSize: 8.5, fontFace: "Calibri", color: INK, bold: true, wrap: true
    });
    s.addText(tier, {
      x: x + 0.1, y: 4.5, w: 1.52, h: 0.28,
      fontSize: 8, fontFace: "Calibri", color, bold: true
    });
  });
}

// ══════════════════════════════════════════════════
// SLIDE 10 — CLOSE
// ══════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: TEAL_DK };

  // Background texture lines
  for (let i = 0; i < 10; i++) {
    s.addShape(pres.shapes.LINE, {
      x: 0, y: 0.5 + i * 0.55, w: 10, h: 0,
      line: { color: "0d6b87", width: 0.5 }
    });
  }

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: WHITE, transparency: 70 }, line: { color: WHITE, transparency: 70 }
  });

  s.addText("Ready to talk?", {
    x: 1, y: 1.1, w: 8, h: 1.0,
    fontSize: 46, fontFace: "Georgia", color: WHITE, bold: true, align: "center"
  });
  s.addText("Explore the live demo or book a call to discuss deployment,\ncustomization, and what it would take to make this work for your organization.", {
    x: 1, y: 2.15, w: 8, h: 0.85,
    fontSize: 13, fontFace: "Calibri", color: "b8dde8",
    align: "center", wrap: true
  });

  // Two CTA buttons
  s.addShape(pres.shapes.RECTANGLE, {
    x: 1.75, y: 3.2, w: 2.9, h: 0.72,
    fill: { color: WHITE }, line: { color: WHITE }
  });
  s.addText("View Live Demo", {
    x: 1.75, y: 3.2, w: 2.9, h: 0.72, margin: 0,
    fontSize: 12, fontFace: "Calibri", color: TEAL_DK,
    bold: true, align: "center", valign: "middle"
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.35, y: 3.2, w: 2.9, h: 0.72,
    fill: { type: "none" }, line: { color: WHITE, width: 1.2 }
  });
  s.addText("Book a Call", {
    x: 5.35, y: 3.2, w: 2.9, h: 0.72, margin: 0,
    fontSize: 12, fontFace: "Calibri", color: WHITE,
    bold: true, align: "center", valign: "middle"
  });

  s.addText("vrisks-demo.jermsmit.com", {
    x: 1.75, y: 4.05, w: 2.9, h: 0.28,
    fontSize: 8.5, fontFace: "Calibri", color: "7fd4ed", align: "center"
  });
  s.addText("calendly.com/jermalsmith", {
    x: 5.35, y: 4.05, w: 2.9, h: 0.28,
    fontSize: 8.5, fontFace: "Calibri", color: "b8dde8", align: "center"
  });

  s.addText("Jermal Smith  |  Vendor Risk Assessment  |  github.com/jermsmit", {
    x: 1, y: 5.2, w: 8, h: 0.25,
    fontSize: 8, fontFace: "Calibri", color: "5a9ab5", align: "center"
  });
}

// ── WRITE FILE ─────────────────────────────────────
pres.writeFile({ fileName: "/home/claude/vendor-risk-marketing/vendor-risk-pitch-deck.pptx" })
  .then(() => console.log("Pitch deck written."))
  .catch(err => { console.error(err); process.exit(1); });
