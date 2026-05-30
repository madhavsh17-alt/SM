const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageBreak, TableOfContents
} = require('docx');
const fs = require('fs');

// ─── COLOUR PALETTE ───────────────────────────────────────────────
const C = {
  darkBlue:  "1F3864",
  midBlue:   "2E75B6",
  lightBlue: "D6E4F0",
  accentGreen:"1E6B2E",
  lightGreen:"E2EFDA",
  accentRed: "C00000",
  lightRed:  "FCE4D6",
  lightGray: "F2F2F2",
  gold:      "BF8F00",
  lightGold: "FFF2CC",
  white:     "FFFFFF",
};

// ─── HELPERS ──────────────────────────────────────────────────────
const border1 = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders  = { top: border1, bottom: border1, left: border1, right: border1 };
const cellMar  = { top: 80, bottom: 80, left: 160, right: 160 };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: C.darkBlue })]
  });
}
function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color: C.midBlue })]
  });
}
function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 60 },
    children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: C.accentGreen })]
  });
}
function para(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 60 },
    children: [new TextRun({ text, font: "Arial", size: 22, ...opts })]
  });
}
function bullet(text, bold=false) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold })]
  });
}
function numbered(text, bold=false) {
  return new Paragraph({
    numbering: { reference: "numbers", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold })]
  });
}
function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}
function blankLine() { return new Paragraph({ children: [new TextRun("")] }); }

function coloured(text, bg, txtColor = C.white) {
  return new Paragraph({
    spacing: { before: 120, after: 60 },
    shading: { fill: bg, type: ShadingType.CLEAR },
    children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: txtColor })]
  });
}

function infoBox(label, text, bg = C.lightBlue, labelColor = C.midBlue) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({ children: [new TableCell({
        borders, margins: cellMar,
        shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        children: [
          new Paragraph({ children: [new TextRun({ text: label, font: "Arial", size: 22, bold: true, color: labelColor })] }),
          new Paragraph({ children: [new TextRun({ text, font: "Arial", size: 22 })] })
        ]
      })] })
    ]
  });
}

function twoColTable(rows, header1, header2, w1=4680, w2=4680) {
  const hdrBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
  const hdrBorders = { top: hdrBorder, bottom: hdrBorder, left: hdrBorder, right: hdrBorder };
  const headerRow = new TableRow({
    children: [
      new TableCell({ borders: hdrBorders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: w1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: header1, font: "Arial", size: 22, bold: true, color: C.white })] })] }),
      new TableCell({ borders: hdrBorders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: w2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: header2, font: "Arial", size: 22, bold: true, color: C.white })] })] })
    ]
  });
  const dataRows = rows.map(([a, b], i) => new TableRow({
    children: [
      new TableCell({ borders, margins: cellMar, shading: { fill: i%2===0 ? C.lightGray : C.white, type: ShadingType.CLEAR }, width: { size: w1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20 })] })] }),
      new TableCell({ borders, margins: cellMar, shading: { fill: i%2===0 ? C.lightGray : C.white, type: ShadingType.CLEAR }, width: { size: w2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: b, font: "Arial", size: 20 })] })] })
    ]
  }));
  return new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [w1, w2], rows: [headerRow, ...dataRows] });
}

function threeColTable(rows, h1t, h2t, h3t, w1=3120, w2=3120, w3=3120) {
  const headerRow = new TableRow({
    children: [h1t, h2t, h3t].map((h, idx) => {
      const w = [w1, w2, w3][idx];
      return new TableCell({ borders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: w, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: h, font: "Arial", size: 22, bold: true, color: C.white })] })] });
    })
  });
  const dataRows = rows.map(([a, b, c], i) => new TableRow({
    children: [[a,w1],[b,w2],[c,w3]].map(([txt, w]) => new TableCell({ borders, margins: cellMar, shading: { fill: i%2===0 ? C.lightGray : C.white, type: ShadingType.CLEAR }, width: { size: w, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: txt, font: "Arial", size: 20 })] })] }))
  }));
  return new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [w1,w2,w3], rows: [headerRow, ...dataRows] });
}

function sectionDivider(text) {
  return new Paragraph({
    spacing: { before: 360, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: C.midBlue } },
    shading: { fill: C.darkBlue, type: ShadingType.CLEAR },
    children: [new TextRun({ text: "  " + text, font: "Arial", size: 28, bold: true, color: C.white })]
  });
}

function alertBox(label, text, bg = C.lightGold, lc = C.gold) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
    rows: [new TableRow({ children: [new TableCell({
      borders, margins: cellMar, shading: { fill: bg, type: ShadingType.CLEAR }, width: { size: 9360, type: WidthType.DXA },
      children: [
        new Paragraph({ children: [new TextRun({ text: label, font: "Arial", size: 22, bold: true, color: lc })] }),
        ...(Array.isArray(text) ? text.map(t => new Paragraph({ children: [new TextRun({ text: t, font: "Arial", size: 21 })] })) : [new Paragraph({ children: [new TextRun({ text, font: "Arial", size: 21 })] })])
      ]
    })] })]
  });
}

// ─── TITLE PAGE ────────────────────────────────────────────────────
const titlePageContent = [
  blankLine(), blankLine(), blankLine(),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 240, after: 120 }, children: [new TextRun({ text: "DSE-4.3 SUSTAINABLE MARKETING", font: "Arial", size: 52, bold: true, color: C.darkBlue })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "B.Com. (Hons.) — University of Delhi", font: "Arial", size: 28, color: C.midBlue })] }),
  blankLine(),
  new Paragraph({ alignment: AlignmentType.CENTER, shading: { fill: C.midBlue, type: ShadingType.CLEAR }, spacing: { before: 120, after: 120 }, children: [new TextRun({ text: "  COMPLETE EXAMINATION-ORIENTED STUDY GUIDE  ", font: "Arial", size: 28, bold: true, color: C.white })] }),
  blankLine(),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680], rows: [
    new TableRow({ children: [
      new TableCell({ borders, margins: cellMar, shading: { fill: C.lightBlue, type: ShadingType.CLEAR }, width: { size: 4680, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Target Score: 85+ / 90", font: "Arial", size: 24, bold: true, color: C.darkBlue })] })] }),
      new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGreen, type: ShadingType.CLEAR }, width: { size: 4680, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "5 Units | 5 Questions | 18 Marks Each", font: "Arial", size: 24, bold: true, color: C.accentGreen })] })] })
    ] })
  ] }),
  blankLine(),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Contains: Model Answers • PYQ Analysis • Keywords • Case Studies • Revision Notes", font: "Arial", size: 22, italics: true, color: C.midBlue })] }),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// EXAM STRATEGY & PYQ ANALYSIS
// ═══════════════════════════════════════════════════════════════════
const examStrategyContent = [
  sectionDivider("EXAM STRATEGY & PAPER ANALYSIS"),
  blankLine(),
  h2("Paper Pattern (DSE-4.3)"),
  twoColTable([
    ["Total Questions","5 (One per unit)"],
    ["Choice","Each Q has 2 options (A or B)"],
    ["Format per Q","18-mark standalone OR two 9-mark parts"],
    ["Total Marks","90"],
    ["Duration","3 Hours"],
    ["Medium","English or Hindi"],
  ], "Parameter","Detail"),
  blankLine(),

  h2("⚡ PYQ Pattern Analysis — Confirmed Repeated Topics"),
  alertBox("🔴 MOST FREQUENTLY TESTED TOPICS (Based on Past Papers)", [
    "Unit 1: Sustainability Marketing concept + Pillars [APPEARS EVERY YEAR as 9-marker]",
    "Unit 1: Triple Bottom Line — definition + significance [9-marker, very likely 18-marker]",
    "Unit 1: Evolution of Sustainability Marketing [9-marker]",
    "Unit 1: Ethical Decision Making in SM [9-marker alternative]",
    "Unit 2: STP in Sustainability Marketing [9-marker]",
    "Unit 2: Indian companies integrating sustainability [18-marker or 9+9]",
    "Unit 2: Sustainable Marketing Mix [9-marker — appears with Unit 4 overlap]",
    "Unit 3: Attitude-Behaviour Inconsistency [CONFIRMED in PYQ — 18-marker]",
    "Unit 4: 3 R's — Recycle, Reuse, Reduce [9-marker]",
    "Unit 4: Sustainable Branding and Packaging [9-marker]",
    "Unit 4: Sustainable Supply Chain [9-marker]",
    "Unit 5: Legal Framework India [18-marker or 9+9]",
  ], C.lightRed, C.accentRed),
  blankLine(),

  h2("Unit-wise Probability Matrix"),
  threeColTable([
    ["Triple Bottom Line","⭐⭐⭐⭐⭐","MUST PREPARE — confirmed PYQ"],
    ["SM Concept & Pillars","⭐⭐⭐⭐⭐","Appears every year"],
    ["Evolution of SM","⭐⭐⭐⭐","Strong probability"],
    ["SDGs & SM linkage","⭐⭐⭐⭐","Part of 9+9 combo"],
    ["Ethical Decision Making","⭐⭐⭐","Alternative option"],
    ["Sustainability vs Profitability","⭐⭐⭐","Rising trend"],
    ["STP for Sustainability","⭐⭐⭐⭐","Confirmed PYQ"],
    ["Holistic Marketing / MktEnv","⭐⭐⭐","Medium priority"],
    ["Indian company examples","⭐⭐⭐⭐⭐","18-marker confirmed"],
    ["Attitude-Behaviour Gap","⭐⭐⭐⭐⭐","CONFIRMED PYQ 18-marker"],
    ["Sustainable Consumer Behaviour","⭐⭐⭐⭐","Likely 9-marker"],
    ["Mindful/Responsible Consumption","⭐⭐⭐","9-marker part"],
    ["3 R's of Sustainability","⭐⭐⭐⭐","Confirmed PYQ 9-marker"],
    ["Sustainable Branding & Packaging","⭐⭐⭐⭐","Strong probability"],
    ["Sustainable Supply Chain","⭐⭐⭐⭐","Examiners' favourite"],
    ["Sustainable Pricing & Communication","⭐⭐⭐","9-marker component"],
    ["Legal Framework India","⭐⭐⭐⭐⭐","Unit 5 anchor topic"],
    ["Role of SM in Global Network","⭐⭐⭐","Likely part b of Unit 5"],
  ], "Topic","Probability","Examiner Tip"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT 1
// ═══════════════════════════════════════════════════════════════════
const unit1Content = [
  sectionDivider("UNIT 1: INTRODUCTION TO SUSTAINABILITY MARKETING"),
  alertBox("🎯 Unit 1 Exam Strategy", [
    "Most likely format: 9+9 (two 9-mark questions) rather than one 18-marker",
    "Probable combinations: (a) Sustainability concept + SDGs  OR  (b) Evolution of SM + Pillars",
    "OR: (a) Triple Bottom Line  OR  (b) Ethical Decision Making",
    "MUST KNOW: TBL definition, 3 pillars of SM, 17 SDGs (at least 5–6 key ones), Evolution stages",
  ], C.lightGold, C.gold),
  blankLine(),

  h2("1.1 Sustainability — Concept & Definition"),
  infoBox("📖 DEFINITION (Reproduce verbatim in exam):",
    "Sustainability means meeting the needs of the present generation without compromising the ability of future generations to meet their own needs. — Brundtland Commission, 1987 (WCED Our Common Future)"),
  blankLine(),
  para("Sustainability rests on THREE dimensions (the '3 Ps'):", { bold: true }),
  twoColTable([
    ["People (Social)","Fair wages, community welfare, labour rights, health, education"],
    ["Planet (Environmental)","Reducing carbon footprint, protecting biodiversity, clean water, green energy"],
    ["Profit (Economic)","Long-term financial viability, equitable distribution of wealth"],
  ], "Dimension","Scope"),
  blankLine(),

  para("Key Issues in Sustainability:", { bold: true }),
  bullet("Climate change and global warming"),
  bullet("Depletion of natural resources (water, minerals, forests)"),
  bullet("Rising inequality and social injustice"),
  bullet("Plastic pollution and waste management"),
  bullet("Loss of biodiversity"),
  bullet("Energy poverty and access to clean energy"),
  blankLine(),

  h2("1.2 SDGs (Sustainable Development Goals)"),
  infoBox("📖 What are SDGs?",
    "The 17 Sustainable Development Goals were adopted by the United Nations in September 2015 as part of the 2030 Agenda for Sustainable Development. They replaced the Millennium Development Goals (MDGs) and provide a blueprint for peace and prosperity for people and the planet by 2030."),
  blankLine(),
  para("17 SDGs — Memorisation Trick: 'No Poverty Zero Hunger — Good Health, Education, Gender Equality — Clean Water, Affordable Energy — Decent Work, Industry, Reduced Inequalities — Sustainable Cities, Responsible Consumption — Climate Action, Life Below Water, Life on Land — Peace, Partnerships'", { italics: true }),
  blankLine(),
  threeColTable([
    ["SDG 1","No Poverty","End poverty in all forms everywhere"],
    ["SDG 2","Zero Hunger","End hunger, achieve food security"],
    ["SDG 3","Good Health","Ensure healthy lives and well-being"],
    ["SDG 4","Quality Education","Inclusive, equitable quality education"],
    ["SDG 7","Clean Energy","Affordable, reliable, sustainable energy"],
    ["SDG 8","Decent Work","Promote sustained economic growth"],
    ["SDG 12","Responsible Consumption","Sustainable consumption & production"],
    ["SDG 13","Climate Action","Combat climate change and its impacts"],
    ["SDG 17","Partnerships","Revitalise global partnerships"],
  ], "SDG #","Title","Marketing Relevance"),
  blankLine(),
  para("SDGs most linked to Sustainability Marketing: SDG 12 (Responsible Consumption & Production) is the MOST directly linked. Also SDG 13 (Climate), SDG 8 (Decent Work), SDG 11 (Sustainable Cities).", { bold: true }),
  blankLine(),

  h2("1.3 Sustainability Marketing — Concept, Rationale & Evolution"),
  infoBox("📖 DEFINITION (Peattie & Belz — Prescribed Reading):",
    "Sustainability Marketing is the process of creating, communicating, and delivering value to customers in a way that manages the relationships between customers, society, and the environment so as to meet the objectives of consumers and society, both now and in the future."),
  blankLine(),
  para("Simpler definition for exams:", { bold: true }),
  infoBox("Exam-Friendly Definition:",
    "Sustainability Marketing is a form of marketing that focuses on promoting products and services in a way that is environmentally sound, socially responsible, and economically viable — satisfying present consumer needs without harming future generations."),
  blankLine(),

  h3("Rationale for Sustainability Marketing"),
  bullet("Growing consumer awareness about environmental and social issues"),
  bullet("Government regulations (EPR, plastic ban, emission norms)"),
  bullet("Competitive advantage — green products command premium"),
  bullet("Investor pressure for ESG (Environmental, Social, Governance) compliance"),
  bullet("Resource scarcity — sustainable use reduces long-term costs"),
  bullet("Brand reputation and trust building"),
  bullet("Global commitments — Paris Agreement, SDGs"),
  blankLine(),

  h3("Evolution of Sustainability Marketing — STAGES (High Probability 9-marker)"),
  para("Evolution can be traced through 5 stages (Fuller's framework):"),
  threeColTable([
    ["Stage 1: Pre-Industrial","Before 1900","Small-scale production, minimal pollution, local trade"],
    ["Stage 2: Industrial Era","1900–1960","Mass production, resource exploitation, pollution ignored"],
    ["Stage 3: Environmental Awakening","1960s–1980s","Rachel Carson's 'Silent Spring' (1962), first Earth Day (1970), growing pollution concern"],
    ["Stage 4: Green Marketing","1980s–2000s","Eco-labels, recyclable packaging, green advertising"],
    ["Stage 5: Sustainability Marketing","2000s–present","Holistic approach: TBL, SDGs, stakeholder engagement, circular economy"],
  ], "Stage","Period","Key Feature"),
  blankLine(),
  para("Key milestones to mention: Brundtland Report 1987, Rio Earth Summit 1992, Kyoto Protocol 1997, Paris Agreement 2015, SDGs 2015", { bold: true }),
  blankLine(),

  h2("1.4 Pillars of Sustainability Marketing"),
  infoBox("🔑 KEY EXAM FRAMEWORK — The 5 Pillars of Sustainability Marketing (Belz & Peattie):",
    "1. Consumer Orientation  2. Competitor Orientation  3. Societal Orientation  4. Environmental Orientation  5. Long-term Orientation"),
  blankLine(),
  threeColTable([
    ["1. Consumer Orientation","Understand real needs and wants, not just stated preferences","ITC offering eco-friendly Classmate notebooks"],
    ["2. Competitor Orientation","Monitor and respond to competitors' sustainability practices","Maruti responding to Tata Nexon EV with electric Alto"],
    ["3. Societal Orientation","Consider broader society, not just target segment","HUL Lifebuoy's handwashing campaign in rural India"],
    ["4. Environmental Orientation","Reduce environmental impact across entire value chain","Infosys achieving carbon neutrality by 2020"],
    ["5. Long-term Orientation","Plan for decades, not quarterly results","Tata's 100-year sustainability vision"],
  ], "Pillar","Explanation","Indian Example"),
  blankLine(),

  h2("1.5 Triple Bottom Line (TBL) — HIGH PRIORITY TOPIC"),
  alertBox("⭐ CONFIRMED PYQ TOPIC — TBL appears as 9-marker every year", "Prepare both 9-mark and 18-mark versions", C.lightRed, C.accentRed),
  blankLine(),
  infoBox("📖 DEFINITION (John Elkington, 1994):",
    "Triple Bottom Line is a sustainability framework that expands the traditional reporting framework to include ecological (environmental) and social performance in addition to financial performance. The three Ps stand for: PEOPLE (Social) + PLANET (Environmental) + PROFIT (Economic)."),
  blankLine(),
  para("TBL DIAGRAM — Draw this in your answer sheet:", { bold: true }),

  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120], rows: [
    new TableRow({ children: [
      new TableCell({ borders, margins: cellMar, shading: { fill: "2E75B6", type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "PEOPLE", font: "Arial", size: 24, bold: true, color: C.white })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "(Social Bottom Line)", font: "Arial", size: 20, italics: true, color: C.white })] })
      ]}),
      new TableCell({ borders, margins: cellMar, shading: { fill: "1E6B2E", type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "PLANET", font: "Arial", size: 24, bold: true, color: C.white })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "(Environmental Bottom Line)", font: "Arial", size: 20, italics: true, color: C.white })] })
      ]}),
      new TableCell({ borders, margins: cellMar, shading: { fill: "BF8F00", type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "PROFIT", font: "Arial", size: 24, bold: true, color: C.white })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "(Economic Bottom Line)", font: "Arial", size: 20, italics: true, color: C.white })] })
      ]})
    ]}),
    new TableRow({ children: [
      new TableCell({ borders, margins: cellMar, shading: { fill: C.lightBlue, type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ children: [new TextRun({ text: "• Fair wages & labour rights\n• Community health\n• Gender equality\n• Human rights\n• Social equity", font: "Arial", size: 20 })] })
      ]}),
      new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGreen, type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ children: [new TextRun({ text: "• Carbon footprint\n• Waste reduction\n• Water conservation\n• Biodiversity\n• Clean energy use", font: "Arial", size: 20 })] })
      ]}),
      new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGold, type: ShadingType.CLEAR }, width: { size: 3120, type: WidthType.DXA }, children: [
        new Paragraph({ children: [new TextRun({ text: "• Long-term profitability\n• Revenue growth\n• Cost efficiency\n• Shareholder value\n• Financial stability", font: "Arial", size: 20 })] })
      ]})
    ]})
  ]}),
  blankLine(),

  h3("Significance of TBL in Modern Business"),
  bullet("Moves beyond 'profit-only' thinking to comprehensive value creation"),
  bullet("Helps businesses identify and manage risks — social, environmental, financial"),
  bullet("Meets growing investor demand for ESG reporting"),
  bullet("Builds brand loyalty with socially conscious consumers"),
  bullet("Aligns with global frameworks like SDGs, Paris Agreement, GRI standards"),
  bullet("Attracts better talent who prefer purpose-driven organisations"),
  blankLine(),

  h3("Indian TBL Examples (Use in Answers)"),
  twoColTable([
    ["ITC Limited","Largest FMCG company in India — carbon positive, water positive, solid waste recycling positive. Generates more renewable energy than it consumes."],
    ["Infosys","Achieved carbon neutrality in FY2020. Runs on 43% renewable energy. Invested ₹1,200 crore in sustainability by 2020."],
    ["Tata Steel","Jamshedpur township provides housing, schools, hospitals to employees — 'People' pillar. Also runs afforestation programmes."],
    ["Hindustan Unilever (HUL)","Lifebuoy handwashing campaign reached 1 billion people. Bright Future sustainability programme targets 100% recyclable packaging by 2025."],
  ], "Company","TBL Action"),
  blankLine(),

  h2("1.6 Sustainability vs. Profitability — The Core Challenge"),
  infoBox("Key Tension:",
    "The central challenge of sustainability marketing is that sustainable practices (eco-friendly materials, fair wages, green energy) often INCREASE costs in the short term, squeezing profit margins. Managers must argue the LONG-TERM business case for sustainability."),
  blankLine(),
  para("Arguments FOR Sustainability improving Profitability:", { bold: true }),
  bullet("Cost savings through energy efficiency (e.g., LED lighting, solar panels reduce electricity bills)"),
  bullet("Premium pricing — green consumers pay more (Organic India, Fabindia)"),
  bullet("Regulatory compliance avoids fines and penalties"),
  bullet("Attracts socially responsible investment (SRI) funds"),
  bullet("Reduced waste = lower raw material costs (circular economy)"),
  bullet("First-mover advantage in emerging sustainable product categories"),
  blankLine(),
  para("Arguments AGAINST (short-term view):", { bold: true }),
  bullet("Higher upfront costs of eco-friendly materials and processes"),
  bullet("Investment in R&D for green product development"),
  bullet("Consumer price sensitivity — not all segments pay premium"),
  bullet("Short quarterly reporting cycles discourage long-term investments"),
  blankLine(),

  h2("1.7 Sustainability and Ethical Decision Making"),
  infoBox("Definition:", "Ethical decision making in sustainability marketing involves choosing actions that are not just legally compliant but also morally right — considering impacts on society, environment, and future generations. It is guided by principles of transparency, fairness, honesty, and responsibility."),
  blankLine(),
  para("Key ethical frameworks relevant to SM:", { bold: true }),
  bullet("Utilitarian Ethics — choose action that produces greatest good for greatest number"),
  bullet("Deontological Ethics — follow rules and duties regardless of outcome (e.g., never greenwash)"),
  bullet("Stakeholder Theory — consider interests of ALL stakeholders, not just shareholders"),
  bullet("Virtue Ethics — build an organisational culture of integrity and responsibility"),
  blankLine(),
  para("Ethical issues in SM:", { bold: true }),
  bullet("Greenwashing — making false or misleading environmental claims (e.g., Volkswagen emission scandal)"),
  bullet("Exploitative sourcing — cheap labour in developing countries"),
  bullet("Planned obsolescence — designing products to fail early"),
  bullet("Misleading eco-labels"),
  blankLine(),

  // MODEL ANSWERS UNIT 1
  h2("★ MODEL ANSWER: 9-Mark — Triple Bottom Line"),
  alertBox("Question:", "Define the Triple Bottom Line (TBL) concept and explain its significance in modern business practices. (9 marks)"),
  blankLine(),
  infoBox("INTRODUCTION (2 marks — set context):","Triple Bottom Line (TBL) is one of the most influential frameworks in sustainability management. Coined by John Elkington in 1994 in his book 'Cannibals with Forks', TBL challenges the traditional business model that measures success solely through financial profit. In today's era of climate change, rising inequality, and increasing regulatory scrutiny, TBL offers a more holistic approach to evaluating business performance."),
  blankLine(),
  infoBox("DEFINITION (2 marks):","TBL is a sustainability accounting framework that adds two more 'bottom lines' — Social and Environmental — to the traditional financial bottom line. Often expressed as the '3 Ps': People (social performance), Planet (environmental performance), and Profit (economic performance)."),
  blankLine(),
  para("THE THREE COMPONENTS:", { bold: true }),
  para("1. People (Social Bottom Line): Focuses on fair and beneficial business practices for labour, the host community, and society at large. Metrics include: employee wages, community development, human rights compliance, gender equity, and health & safety standards."),
  para("2. Planet (Environmental Bottom Line): Focuses on sustainable environmental practices. Metrics include: carbon footprint, water usage, waste generated, renewable energy %, and biodiversity impact."),
  para("3. Profit (Economic Bottom Line): Goes beyond traditional profit to include the economic benefits or harm the company brings to society. Not just profit for shareholders but economic value for the entire ecosystem."),
  blankLine(),
  para("SIGNIFICANCE IN MODERN BUSINESS:", { bold: true }),
  numbered("Risk Management: Identifies environmental and social risks before they become financial liabilities."),
  numbered("Investor Attraction: ESG investors (BlackRock, Vanguard) specifically screen for TBL performance before investing."),
  numbered("Regulatory Compliance: SEBI's Business Responsibility and Sustainability Report (BRSR) mandates TBL-style reporting for India's top 1,000 listed companies from FY2023."),
  numbered("Brand Building: Consumers reward transparent companies — Nielsen found 66% of global consumers willing to pay more for sustainable brands."),
  numbered("Employee Retention: Purpose-driven organisations attract millennials who value social responsibility."),
  blankLine(),
  infoBox("INDIAN EXAMPLE (Critical for marks):",
    "ITC Limited is India's best example of TBL in practice. Under its sustainability vision, ITC is carbon positive (sequesters more carbon than it emits), water positive (conserves more water than it uses), and solid waste recycling positive. Its 'e-Choupal' initiative benefits 4 million farmers (People), its green buildings reduce energy use (Planet), and it generates ₹18,000+ crore revenue annually (Profit)."),
  blankLine(),
  infoBox("CONCLUSION (1 mark):","TBL is no longer a voluntary framework but an essential strategic tool. Companies that embed TBL into their core strategy are better positioned for long-term survival, stakeholder trust, and competitive advantage in an increasingly sustainability-conscious global marketplace."),
  blankLine(),

  h2("★ MODEL ANSWER: 9-Mark — Sustainability Marketing Concept & Pillars"),
  alertBox("Question:", "Explain the concept of Sustainability Marketing. What are the pillars of Sustainability Marketing? (9 marks)"),
  blankLine(),
  infoBox("INTRODUCTION:",
    "Traditional marketing focused exclusively on creating and delivering value to satisfy customer needs for profit. However, the growing environmental crisis, social inequality, and resource depletion demanded a transformation. Sustainability Marketing emerged as a response — embedding ecological and social responsibility into the very core of marketing strategy."),
  blankLine(),
  para("DEFINITION (Belz & Peattie, 2012):", { bold: true }),
  infoBox("Exam Definition:","Sustainability Marketing is building and maintaining sustainable relationships with customers, the social environment, and the natural environment. It creates, delivers, and communicates value to customers while managing the impact of business activities on natural and social environments so as to meet current and future stakeholder expectations."),
  blankLine(),
  para("WHY SUSTAINABILITY MARKETING IS NEEDED — Key Drivers:", { bold: true }),
  bullet("Environmental degradation (climate change, plastic crisis, deforestation)"),
  bullet("SDG commitments by governments and corporations"),
  bullet("Consumer shift — 73% of millennials willing to pay premium for sustainable products (Nielsen 2023)"),
  bullet("Regulatory pressure — India's Extended Producer Responsibility (EPR) norms, BRSR"),
  blankLine(),
  para("THE FIVE PILLARS OF SUSTAINABILITY MARKETING:", { bold: true }),
  threeColTable([
    ["1. Consumer Orientation","Understand true consumer needs, including unspoken environmental and social expectations","Patanjali understanding Indian consumer's preference for natural, Ayurvedic products"],
    ["2. Competitor Orientation","Monitor sustainability strategies of rivals; don't just react but proactively lead","Amul introducing compostable packaging to stay ahead of dairy competitors"],
    ["3. Societal Orientation","Marketing decisions must consider effects on broader society beyond the target market","HUL's 'Shakti' programme empowering 135,000 rural women entrepreneurs"],
    ["4. Environmental Orientation","Minimise ecological impact at every stage — sourcing, production, packaging, distribution, end-of-life","Infosys achieving carbon neutrality, powering offices with 100% renewable energy"],
    ["5. Long-term Orientation","Adopt a 10–20 year perspective; short-term profitability may be sacrificed for long-term sustainability","Tata Group's 100-year vision for sustainable operations"],
  ], "Pillar","Meaning","Indian Example"),
  blankLine(),
  infoBox("CONCLUSION:",
    "The five pillars collectively shift marketing from a transactional, profit-centric activity to a transformational, purpose-driven process. Companies that embed these pillars into their marketing strategy build enduring competitive advantage while contributing to the SDGs and the collective well-being of society and the planet."),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT 2
// ═══════════════════════════════════════════════════════════════════
const unit2Content = [
  sectionDivider("UNIT 2: SUSTAINABILITY MARKETING OPPORTUNITIES"),
  alertBox("🎯 Unit 2 Exam Strategy", [
    "Most likely: 9+9 format",
    "Combination 1: STP for Sustainability (9) + Sustainable Marketing Mix (9)",
    "Combination 2: Indian company examples (18-mark) — VERY HIGH PROBABILITY",
    "Combination 3: Marketing Environment (9) + Holistic Approach (9)",
    "MUST PREPARE: STP framework applied to sustainability, and at least 3 Indian company examples",
  ], C.lightGold, C.gold),
  blankLine(),

  h2("2.1 Sustainability Marketing Environment"),
  infoBox("Definition:","The sustainability marketing environment consists of all internal and external forces and factors that affect a company's ability to develop and maintain sustainable marketing strategies. It includes macro-level forces (PESTEL) and micro-level forces (stakeholders)."),
  blankLine(),
  para("MACRO ENVIRONMENT — PESTEL Analysis for Sustainability:", { bold: true }),
  threeColTable([
    ["Political (P)","Government policies, regulations, treaties","India's National Action Plan on Climate Change; Paris Agreement"],
    ["Economic (E)","Green economy trends, circular economy","Rise of ESG investing; green bond market in India (₹16,000 cr issued 2022)"],
    ["Social (S)","Consumer awareness, social norms, demographics","Growing urban middle class demanding eco-products; LOHAS consumers"],
    ["Technological (T)","Clean tech, IoT, renewable energy","Solar panels, EV technology, blockchain for supply chain transparency"],
    ["Environmental (En)","Climate change, resource scarcity, natural disasters","Increasing extreme weather events driving corporate action"],
    ["Legal (L)","Environmental laws, EPR, eco-labelling rules","Plastic Waste Management Rules 2016; E-waste Rules 2022"],
  ], "Factor","Sustainability Dimension","India Example"),
  blankLine(),

  h2("2.2 STP for Sustainability Marketing — HIGH PRIORITY"),
  h3("Sustainable Market Segmentation"),
  infoBox("Definition:","Sustainable market segmentation is the process of dividing the market into distinct groups of consumers based on their environmental values, social attitudes, and sustainability behaviour."),
  blankLine(),
  para("BASES OF SEGMENTATION FOR SUSTAINABILITY:", { bold: true }),
  twoColTable([
    ["Psychographic","Eco-consciousness level, values, LOHAS lifestyle, environmental attitude"],
    ["Behavioural","Purchase of organic/green products, recycling behaviour, energy use"],
    ["Demographic","Age (millennials more eco-conscious), income (premium green segment), education"],
    ["Geographic","Urban eco-consumers vs rural traditional consumers; climate-affected regions"],
    ["Benefit-based","Health benefits (organic food), cost savings (solar), ethical satisfaction (fair trade)"],
  ], "Basis","Sustainability Application"),
  blankLine(),
  para("CONSUMER SEGMENTS (Paul Ray & Sherry Anderson model):", { bold: true }),
  threeColTable([
    ["LOHAS (Lifestyle of Health and Sustainability)","Highly eco-conscious, willing to pay premium","Buyers of organic food, electric vehicles, yoga, fair trade"],
    ["Naturalites","Primarily concerned with personal health and wellness","Buy organic food but not necessarily for environment"],
    ["Drifters","Follow trends; eco-conscious when convenient","Will buy eco-products if they are affordable and trendy"],
    ["Conventionals","Pragmatic; adopt sustainability only when economically beneficial","Switch to LED bulbs, solar panels only when cost-justified"],
    ["Unconcerned","Low environmental awareness; not motivated by sustainability","Price-driven purchasers; ignore eco-labels"],
  ], "Segment","Characteristics","Buying Behaviour"),
  blankLine(),

  h3("Sustainable Targeting"),
  para("After segmentation, the company selects which sustainability segments to target:"),
  bullet("Concentrated targeting: Focus exclusively on LOHAS segment (e.g., Organic India, Forest Essentials)"),
  bullet("Differentiated targeting: Different products for different sustainability segments (e.g., Tata Motors — EVs for LOHAS, CNG for Conventionals)"),
  bullet("Mass marketing with green claim: Broad market + sustainability positioning (e.g., HUL's 'Bright Future' campaign)"),
  blankLine(),

  h3("Sustainable Positioning"),
  infoBox("Definition:","Sustainable positioning is creating a distinct, credible sustainability-based image in the minds of target consumers."),
  blankLine(),
  twoColTable([
    ["Eco-Performance","Position as high-performing AND sustainable","Tesla — fastest car AND zero emission"],
    ["Social Impact","Position based on social contribution","TOMS — buy one, give one shoe to a child in need"],
    ["Natural/Organic","Position based on natural ingredients","Patanjali — natural, pure, Indian"],
    ["Cost-Efficiency","Green products save money","Havells LED — 'Less Bijli, More Ujali'"],
    ["Premium Ethical","Position as luxury + ethical","Forest Essentials — luxury Ayurvedic products"],
  ], "Positioning Strategy","Example"),
  blankLine(),

  h2("2.3 Creating Value through Sustainability — Sustainable Marketing Mix"),
  para("A sustainable marketing mix adapts the traditional 4Ps to incorporate sustainability objectives. (Note: Detailed 4P analysis is in Unit 4 — briefly introduce here)"),
  twoColTable([
    ["Product (Sustainable)","Eco-designed, durable, recyclable, minimal packaging"],
    ["Price (Sustainable)","Value-based pricing; fair trade pricing; life-cycle cost pricing"],
    ["Place (Sustainable)","Local sourcing, green logistics, reduced distribution miles"],
    ["Promotion (Sustainable)","Honest eco-claims, no greenwashing, storytelling about social impact"],
  ], "P","Sustainability Dimension"),
  blankLine(),

  h2("2.4 Holistic Approach to Sustainability"),
  infoBox("Definition:","The holistic approach to sustainability marketing means viewing the entire business system — not just isolated products or campaigns — through a sustainability lens. It integrates sustainability into every function: R&D, sourcing, manufacturing, distribution, marketing, and after-sales."),
  blankLine(),
  para("Components of Holistic Sustainability Marketing:", { bold: true }),
  bullet("Internal Marketing: Train and motivate employees to be sustainability champions"),
  bullet("Integrated Marketing: Ensure all marketing communications consistently convey sustainability message"),
  bullet("Relationship Marketing: Build long-term partnerships with eco-conscious suppliers, NGOs, regulators"),
  bullet("Societal/Performance Marketing: Measure and report social, environmental, and financial outcomes"),
  blankLine(),

  h2("★ MODEL ANSWER: 18-Mark — Indian Companies Integrating Sustainability"),
  alertBox("Question (Confirmed PYQ):", "Provide two examples of Indian companies or brands that have effectively integrated sustainability into their marketing strategies. What made these strategies successful? (18 marks)"),
  blankLine(),
  infoBox("INTRODUCTION:",
    "India is witnessing a transformational shift where leading corporations are embedding sustainability at the core of their business models and marketing strategies. Driven by regulatory requirements, changing consumer preferences, and the SDG framework, Indian companies like ITC Limited and Hindustan Unilever (HUL) have emerged as global benchmarks in sustainable marketing."),
  blankLine(),
  h3("EXAMPLE 1: ITC Limited — A Masterclass in Triple Bottom Line Marketing"),
  twoColTable([
    ["Industry","FMCG, Hotels, Agri-Business, Packaging, IT"],
    ["Sustainability Status","Carbon Positive, Water Positive, Solid Waste Recycling Positive"],
    ["Key Programme","'Responsible Luxury' + e-Choupal + Watershed Development"],
    ["SDGs Addressed","SDG 2 (Zero Hunger), SDG 8 (Decent Work), SDG 12 (Responsible Consumption), SDG 13 (Climate)"],
  ], "Parameter","Detail"),
  blankLine(),
  para("Marketing Strategy Elements:", { bold: true }),
  numbered("Product Strategy: ITC's 'Classmate' notebooks use certified sustainable paper; 'Savlon' uses eco-friendly packaging."),
  numbered("Social Mission: e-Choupal programme — digital kiosks in rural India providing market information to 4 million farmers, reducing dependence on middlemen, increasing farm income (People dimension)."),
  numbered("Environmental Action: ITC has been carbon positive for 17 consecutive years — sequestering more carbon than it emits through afforestation of 6 lakh hectares."),
  numbered("Brand Communication: ITC's sustainability report and advertising consistently highlight its positive environmental balance sheet — creating strong brand differentiation."),
  blankLine(),
  para("Why the Strategy Succeeded:", { bold: true }),
  bullet("Authenticity: ITC's claims are backed by independently verified sustainability reports"),
  bullet("Scale: e-Choupal operates in 35,000 villages — scale builds credibility and media visibility"),
  bullet("Integration: Sustainability is not an add-on but embedded in ITC's core strategy across ALL businesses"),
  bullet("Financial Logic: Green operations reduced costs AND generated ₹18,000+ cr annual revenue"),
  blankLine(),
  h3("EXAMPLE 2: Hindustan Unilever (HUL) — 'Bright Future' Sustainability Strategy"),
  twoColTable([
    ["Parent Company","Unilever PLC (UK) — HUL is its India subsidiary"],
    ["Key Programme","Unilever Sustainable Living Plan (USLP); HUL Bright Future"],
    ["Target","Halve environmental footprint, improve livelihoods of 1 billion people by 2030"],
    ["Key Brands","Dove (social — real beauty), Lifebuoy (health), Surf Excel (water conservation)"],
  ], "Parameter","Detail"),
  blankLine(),
  para("Marketing Strategy Elements:", { bold: true }),
  numbered("Purpose-Driven Branding: Lifebuoy — 'Hand Washing Saves Lives' campaign reached 1 billion people in developing countries including India, improving health outcomes (People + Brand)."),
  numbered("Water Conservation: Surf Excel's 'Daag Achhe Hain' campaign evolved to highlight water-saving wash technology — positioning the brand as environmentally responsible."),
  numbered("Packaging Innovation: HUL committed to 100% recyclable, reusable, or compostable plastic packaging by 2025. Launched refillable sachets in rural India to reduce single-use plastic."),
  numbered("Supply Chain: 'Project Shakti' — trained 135,000 women as micro-distributors in rural India, generating income while solving last-mile distribution (People + Planet — fewer transport miles)."),
  blankLine(),
  para("Why the Strategy Succeeded:", { bold: true }),
  bullet("Consumer Connection: Campaigns addressed real social issues consumers cared about — hygiene, child health, women empowerment"),
  bullet("Business Benefit: 'Sustainable Living Brands' grew 69% faster than the rest of Unilever's portfolio (Unilever 2021 report)"),
  bullet("Regulatory Alignment: HUL's packaging commitments align with India's Plastic Waste Management Rules"),
  bullet("Award Recognition: Multiple EFFIE, Cannes Lions, and sustainability awards reinforce credibility"),
  blankLine(),
  infoBox("CONCLUSION (Key Synthesis):",
    "Both ITC and HUL demonstrate that sustainability marketing, when executed authentically and at scale, is not merely about CSR optics but a core competitive strategy. The key success factors are: authenticity of claims, integration across the value chain, alignment with consumer values, and measurable social/environmental impact. These companies prove that sustainability and profitability are not trade-offs but mutually reinforcing when the strategy is well designed."),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT 3
// ═══════════════════════════════════════════════════════════════════
const unit3Content = [
  sectionDivider("UNIT 3: CONSUMER BEHAVIOUR AND SUSTAINABILITY MARKETING"),
  alertBox("🎯 Unit 3 Exam Strategy", [
    "HIGHEST PROBABILITY 18-marker: Attitude-Behaviour Inconsistency (CONFIRMED PYQ)",
    "Alternative 9+9: Sustainable Consumer Behaviour dimensions (9) + Motives for SCB (9)",
    "Or: Attitude-Behaviour Gap (9) + Mindful/Responsible Consumption (9)",
    "MUST PREPARE: Full model answer on Attitude-Behaviour Inconsistency is non-negotiable",
  ], C.lightRed, C.accentRed),
  blankLine(),

  h2("3.1 Unsustainable Lifestyles"),
  infoBox("Definition:","Unsustainable lifestyles are patterns of consumption and behaviour that exceed the regenerative capacity of the planet — depleting natural resources, generating excessive waste, and causing irreversible environmental damage."),
  blankLine(),
  para("Characteristics of Unsustainable Lifestyles:", { bold: true }),
  bullet("Overconsumption and throwaway culture (fast fashion, single-use plastics)"),
  bullet("High carbon footprints — excessive car use, air travel, meat consumption"),
  bullet("Energy wastefulness — non-renewable energy dependence"),
  bullet("Food waste — India wastes 67 million tonnes of food annually"),
  bullet("Digital overconsumption — data centres consume 1% of global electricity"),
  blankLine(),

  h2("3.2 Dimensions of Sustainable Consumer Behaviour (SCB)"),
  infoBox("Definition (Reisch & Thogersen):", "Sustainable Consumer Behaviour refers to behaviours that are oriented towards meeting the needs of the present in ways that do not compromise the capacity of future generations to meet their own needs."),
  blankLine(),
  twoColTable([
    ["1. Buying Behaviour","Purchasing eco-certified products, fair trade, organic food, energy-efficient appliances"],
    ["2. Non-Buying Behaviour","Refusing to buy environmentally harmful products; reducing overall consumption"],
    ["3. Usage Behaviour","Using products efficiently (turning off lights, conserving water, car-pooling)"],
    ["4. Disposal Behaviour","Recycling, composting, donating used goods, proper e-waste disposal"],
    ["5. Advocacy Behaviour","Influencing others to adopt sustainable behaviour; online activism; boycotts"],
  ], "Dimension","Examples"),
  blankLine(),

  h2("3.3 Motives for Adopting Sustainable Consumer Behaviour"),
  threeColTable([
    ["Intrinsic/Values-Based","Personal values — environmental ethics, concern for future generations, biospheric values","Adopting veganism for animal welfare"],
    ["Health and Safety","Concern for personal and family health","Buying organic food, natural cosmetics"],
    ["Economic/Pragmatic","Cost savings, long-term value","Installing solar panels, buying fuel-efficient cars"],
    ["Social/Normative","Peer pressure, social norms, status signalling","Driving a Tesla for status; reusable bags as social norm"],
    ["Legal/Regulatory","Comply with laws","Switching from single-use plastic due to ban"],
    ["Altruistic","Contribution to society and future generations","Supporting fair trade for developing-country farmers"],
  ], "Motive Type","Explanation","Example"),
  blankLine(),

  h2("3.4 Environmental Consciousness"),
  infoBox("Definition:","Environmental consciousness is an individual's awareness of and sensitivity to environmental issues, combined with attitudes and beliefs that motivate pro-environmental behaviour."),
  blankLine(),
  para("Components:", { bold: true }),
  bullet("Environmental Knowledge — understanding of environmental problems"),
  bullet("Environmental Attitudes — positive feelings towards environmental protection"),
  bullet("Environmental Values — deep-seated beliefs about human-nature relationship"),
  bullet("Environmental Behaviour — actual eco-friendly actions"),
  blankLine(),

  h2("3.5 Attitude-Behaviour Inconsistency — THE #1 EXAM TOPIC"),
  alertBox("⭐ CONFIRMED 18-MARK PYQ TOPIC — Prepare complete model answer", "This is the most important topic in Unit 3 and appears as an 18-marker", C.lightRed, C.accentRed),
  blankLine(),
  infoBox("Definition:","Attitude-Behaviour Inconsistency (also called the 'Green Gap' or 'Values-Action Gap') refers to the phenomenon where consumers express positive environmental attitudes and claim to care about sustainability but do not translate these attitudes into actual sustainable purchase behaviour."),
  blankLine(),
  para("SCALE OF THE PROBLEM:", { bold: true }),
  bullet("Studies show 40-80% of consumers claim to prefer sustainable products"),
  bullet("But only 5-10% actually purchase sustainable alternatives consistently (Bray et al.)"),
  bullet("In India: surveys show 72% claim to be eco-conscious but only 15% consistently buy green products"),
  blankLine(),
  para("THEORIES EXPLAINING ATTITUDE-BEHAVIOUR GAP:", { bold: true }),
  h3("1. Theory of Planned Behaviour (Ajzen, 1991)"),
  twoColTable([
    ["Attitude toward behaviour","Positive attitude towards green products ('I should buy organic')"],
    ["Subjective norms","Social pressure ('My peers buy eco-products')"],
    ["Perceived behavioural control","'I can afford/access green products'"],
    ["Actual Behaviour","Purchase of green products"],
  ], "TPB Component","Sustainability Application"),
  blankLine(),
  para("Gap occurs when: Attitude is positive BUT PBC is low (too expensive, not available) OR subjective norms don't reinforce green behaviour."),
  blankLine(),
  h3("2. Value-Belief-Norm (VBN) Theory (Stern, 2000)"),
  para("Values → Beliefs (about environmental consequences) → Personal Norms (moral obligation) → Pro-environmental Behaviour"),
  para("Gap occurs when personal norms are weak despite positive environmental values."),
  blankLine(),
  h3("3. Heuristic-Systematic Model"),
  para("Consumers use mental shortcuts (heuristics) for routine purchases — default to familiar, cheap, convenient products rather than consciously choosing green alternatives."),
  blankLine(),
  para("CAUSES OF ATTITUDE-BEHAVIOUR INCONSISTENCY:", { bold: true }),
  threeColTable([
    ["Price Premium","Green products cost 20-50% more","Organic milk in India costs 2x regular milk"],
    ["Availability/Accessibility","Eco-products not available in nearby stores","EVs lack charging infrastructure in Tier-2 cities"],
    ["Information Asymmetry","Consumers cannot verify eco-claims","Cannot distinguish genuine vs greenwashed products"],
    ["Habit and Inertia","Existing consumption habits are hard to break","Habitual purchase of regular plastic bags"],
    ["Social Influence","Family/peer group not eco-conscious","'My friends don't care, why should I?'"],
    ["Complexity of Trade-offs","Multiple attributes confuse decision","Organic but imported vs local but non-organic"],
    ["Temporal Gap","Long-term benefits vs immediate costs","'Environment improves in 10 years but I pay more today'"],
    ["Lack of Trust","Scepticism about green claims (greenwashing)","Don't believe 'biodegradable' label on packaging"],
  ], "Cause","Explanation","Indian Example"),
  blankLine(),
  para("STRATEGIES TO BRIDGE THE GAP (for exam — marketers' response):", { bold: true }),
  numbered("Reduce price premium through scale, innovation, government subsidies (e.g., FAME scheme for EVs)"),
  numbered("Improve availability through mainstream retail channels, not just specialty eco-stores"),
  numbered("Make default choice sustainable — 'opt out' of plastic bag rather than 'opt in' for eco bag"),
  numbered("Social proof and influencer marketing — normalise sustainable behaviour"),
  numbered("Eco-labelling and certification (BEE star rating, FSSAI organic label) to build trust"),
  numbered("Loyalty programmes rewarding sustainable choices"),
  numbered("Habit formation through consistent communication and nudges"),
  blankLine(),

  h2("★ MODEL ANSWER: 18-Mark — Attitude-Behaviour Inconsistency"),
  alertBox("Question (Confirmed PYQ):", "Describe the concept of Attitude-Behaviour Inconsistency in sustainable buying decisions. Support your answer with relevant theory and examples. (18 marks)"),
  blankLine(),
  infoBox("INTRODUCTION (2 marks):",
    "One of the most studied paradoxes in sustainable marketing is the 'Green Gap' — the persistent disconnect between consumers' professed environmental attitudes and their actual sustainable purchase behaviour. Despite rising environmental awareness, climate activism, and preference for sustainable products expressed in surveys, actual green purchasing remains a fraction of what attitudinal surveys predict. Understanding this inconsistency is critical for sustainability marketers trying to convert eco-conscious intentions into actual buying behaviour."),
  blankLine(),
  infoBox("DEFINITION (2 marks):","Attitude-Behaviour Inconsistency refers to the gap between a consumer's favourable attitude towards sustainable products or practices and their actual behaviour, which often defaults to conventional, less sustainable alternatives. It is also called the 'Values-Action Gap', 'Green Gap', or 'Intention-Behaviour Gap'."),
  blankLine(),
  para("THEORETICAL FRAMEWORKS (6 marks):", { bold: true }),
  para("1. Theory of Planned Behaviour (Ajzen, 1991): Behaviour is determined by Intention, which is shaped by: (a) Attitude toward the act, (b) Subjective Norms, and (c) Perceived Behavioural Control (PBC). For sustainability, even when attitude is favourable, low PBC (high price, poor availability) and weak subjective norms lead to the gap."),
  para("2. Value-Belief-Norm (VBN) Theory (Stern, 2000): Environmental values → New ecological beliefs → Awareness of consequences → Ascription of responsibility → Personal norm → Pro-environmental behaviour. Each step is a potential break point."),
  para("3. Low-Involvement Processing: Most everyday purchases are low-involvement. Consumers use heuristics — they choose what is familiar, convenient, and cheap. Sustainable choices require effortful, high-involvement decision making."),
  blankLine(),
  para("KEY CAUSES (4 marks):", { bold: true }),
  numbered("Price Premium: In India, organic food is 30-100% more expensive. A consumer who supports sustainability 'in principle' may not pay 2x for organic atta."),
  numbered("Greenwashing Scepticism: After multiple greenwashing scandals (e.g., H&M's 'Conscious Collection' false claims), consumers distrust eco-labels."),
  numbered("Availability Barriers: EVs in India — excellent attitude but lack of charging points in 90% of the country creates behavioural barrier."),
  numbered("Habit and Convenience: Default behaviour in India is to use plastic carry bags — changing a 30-year habit requires significant friction reduction."),
  numbered("Temporal Discounting: Consumers undervalue future environmental benefits relative to immediate price savings."),
  blankLine(),
  para("EMPIRICAL EVIDENCE:", { bold: true }),
  bullet("KPMG India (2023): 71% of Indian consumers claim to prefer sustainable products; only 18% regularly buy them"),
  bullet("Bray et al. study: Attitude-behaviour correlation for eco-products is only 0.38 (moderate) compared to 0.7 for other product categories"),
  bullet("Nielsen Global Survey: 66% willing to pay more for sustainable brands but actual premium paid averages only 5% above market price"),
  blankLine(),
  para("MARKETING STRATEGIES TO BRIDGE THE GAP (2 marks):", { bold: true }),
  numbered("Default Switching: Make sustainable option the default (e.g., digital receipts default, opt-in for paper receipt)"),
  numbered("Subsidise Green: FAME India Scheme subsidises EVs up to ₹1.5 lakh, reducing price barrier"),
  numbered("Social Normalisation: Run campaigns showing that 'everyone is switching' — peer behaviour is powerful"),
  numbered("Eco-label Standardisation: Government-backed labels (Bureau of Energy Efficiency star rating) build trust"),
  numbered("Gamification: Reward eco-behaviour with points, discounts (IKEA's Buy-Back programme)"),
  blankLine(),
  infoBox("INDIAN CASE STUDY:",
    "India's transition to LED bulbs is the best example of bridging the gap. Consumer attitude towards energy efficiency was positive but behaviour was resistant (price of LED was 5x incandescent). EESL (Government entity) bulk-purchased 770 million LEDs, driving prices from ₹350 to ₹70, making them affordable. Result: India saved 38 billion kWh annually. When the economic barrier was removed, the attitude-behaviour gap closed dramatically."),
  blankLine(),
  infoBox("CONCLUSION (2 marks):",
    "Attitude-behaviour inconsistency is not a sign of consumer hypocrisy but a reflection of complex decision-making influenced by economic constraints, social norms, habit, and information barriers. Sustainability marketers must address each barrier systematically — reducing prices, improving access, building trust through transparency, and using behavioural nudges — to convert positive environmental attitudes into consistent green purchasing behaviour."),
  blankLine(),

  h2("3.6 Sustainable Consumption — Beliefs, Social Norms, Values"),
  twoColTable([
    ["Beliefs","Cognitive assessments about environmental consequences of consumption. Strong beliefs → stronger pro-environmental behaviour."],
    ["Social Norms","Descriptive norms (what others do) and injunctive norms (what others approve of). If 'everyone' in your social circle uses reusable bags, it becomes normal."],
    ["Values","Deep-seated orientations: Biospheric (care for environment), Altruistic (care for others), Egoistic (self-interest). Biospheric values most strongly predict sustainable behaviour."],
  ], "Concept","Explanation"),
  blankLine(),

  h2("3.7 Mindful Consumption and Responsible Consumption"),
  twoColTable([
    ["Mindful Consumption","Being aware of the consequences of one's consumption choices — environmental, social, and personal. Involves buying only what is needed, using products fully, and disposing thoughtfully."],
    ["Responsible Consumption","Deliberately choosing products and services that minimise harm and maximise social/environmental benefit. Goes beyond mindfulness to active choice of sustainable options."],
  ], "Concept","Explanation"),
  blankLine(),
  para("Examples:", { bold: true }),
  bullet("Mindful: Buying only enough groceries for the week, avoiding impulse purchases"),
  bullet("Responsible: Choosing fair-trade certified coffee, organic cotton clothing, cruelty-free cosmetics"),
  bullet("Indian example: The 'Zero Waste' movement growing in cities like Bengaluru, Mumbai — composting, bulk buying with reusable containers"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT 4
// ═══════════════════════════════════════════════════════════════════
const unit4Content = [
  sectionDivider("UNIT 4: SUSTAINABILITY AND MARKETING MIX DECISIONS"),
  alertBox("🎯 Unit 4 Exam Strategy", [
    "Likely 9+9 format",
    "Combination 1: 3 R's (9) + Sustainable Branding & Packaging (9)",
    "Combination 2: Sustainable Supply Chain (9) + Sustainable Pricing (9)",
    "Combination 3: Full Sustainable Marketing Mix (18)",
    "MUST PREPARE: 3 R's framework, Sustainable Branding, Supply Chain model",
  ], C.lightGold, C.gold),
  blankLine(),

  h2("4.1 The 3 R's: Recycle, Reuse, Reduce"),
  infoBox("Framework Origin:","The 3 R's are the foundational hierarchy of sustainable waste management, first popularised by the UN Environment Programme. 'Reduce' is most important, then 'Reuse', then 'Recycle'. They form the basis of circular economy thinking."),
  blankLine(),
  threeColTable([
    ["REDUCE (Most Important)","Minimise the consumption of resources and generation of waste at source","Reducing packaging size; paperless offices; concentrated detergent (fewer bottles)"],
    ["REUSE","Extend product life by reusing items in original or different form before disposal","Refillable ink cartridges; returnAble glass bottles (dairy); second-hand markets"],
    ["RECYCLE","Process used materials into new products, preventing waste from going to landfill","PET bottle to polyester fabric; aluminium cans recycled (saves 95% energy vs virgin aluminium)"],
  ], "R","Meaning","Indian/Global Example"),
  blankLine(),
  para("Extended Versions — 5 R's or 7 R's (mention for higher marks):", { bold: true }),
  bullet("Refuse: Don't accept unnecessary items (plastic straws, single-use bags)"),
  bullet("Repair: Fix broken items instead of replacing"),
  bullet("Rot (Compost): Organic waste to compost"),
  blankLine(),

  h3("How Companies Apply 3 R's in Marketing"),
  twoColTable([
    ["Product Design","Design for disassembly, durability, recyclability (Philips' 'CircularPro' batteries)"],
    ["Packaging","Reduce packaging weight; use recycled content; returnable formats (ITC returnable jars)"],
    ["Logistics","Reduce transport; reuse pallets/crates; recycle delivery packaging"],
    ["Consumer Communication","'Return and Earn' programmes; recycling guides on packaging; QR codes for disposal instructions"],
  ], "Marketing Function","3R Application"),
  blankLine(),
  para("Indian Case — ITC WelcomGreen: ITC's hotel chain uses 3 R's extensively — reduces food waste through precise meal planning (reduces 40% food waste), reuses linen bags for storage, and recycles 95% of operational waste. Positioned as 'Responsible Luxury'."),
  blankLine(),

  h2("4.2 Sustainable Products"),
  infoBox("Definition:","A sustainable product is one that is designed, produced, distributed, used, and disposed of in a manner that minimises its negative impact on the environment and society, while maintaining or improving quality of life."),
  blankLine(),
  para("Characteristics of Sustainable Products:", { bold: true }),
  bullet("Designed for longevity and durability (reducing replacement frequency)"),
  bullet("Made from recycled, recyclable, or renewable materials"),
  bullet("Energy efficient in use phase"),
  bullet("Minimal and recyclable packaging"),
  bullet("Safe for human health — no toxic chemicals"),
  bullet("Ethically sourced and produced"),
  blankLine(),
  para("Product Life-Cycle Assessment (LCA): A tool to evaluate environmental impact at every stage — raw material extraction, manufacturing, distribution, use, end-of-life disposal. Essential for sustainable product development."),
  blankLine(),

  h2("4.3 Sustainable Branding and Packaging — HIGH PRIORITY"),
  h3("Sustainable Branding"),
  infoBox("Definition:","Sustainable branding is the process of building a brand identity that genuinely reflects and promotes the company's environmental and social commitments. It goes beyond green advertising to embedding sustainability into the brand's core values, promise, and actions."),
  blankLine(),
  para("PILLARS OF SUSTAINABLE BRANDING:", { bold: true }),
  twoColTable([
    ["Authenticity","Claims must be verifiable and honest. No greenwashing."],
    ["Transparency","Open about supply chain, ingredient sourcing, environmental impact."],
    ["Purpose","Brand exists for a social/environmental mission beyond profit."],
    ["Consistency","Sustainability message consistent across all touchpoints."],
    ["Engagement","Involve consumers in the sustainability journey."],
  ], "Pillar","Explanation"),
  blankLine(),
  para("THE GREENWASHING RISK: Brands must avoid vague, unsubstantiated eco-claims. The FTC Green Guides (USA) and India's ASCI guidelines provide frameworks. Example of greenwashing: Volkswagen's 'clean diesel' scandal — marketed diesel cars as eco-friendly while installing defeat devices to cheat emissions tests."),
  blankLine(),
  twoColTable([
    ["Patagonia (Global)","'Don't Buy This Jacket' campaign — asked consumers to buy less, recycle more. Radical honesty built extreme brand loyalty. 40% sales increase."],
    ["The Body Shop (Global)","'Against Animal Testing' — first major cosmetics brand to campaign against testing. Built ethical identity over 40 years."],
    ["Fabindia (India)","Handcrafted, organic, India-made positioning. Supports 55,000 artisan families. Premium pricing justified by social impact."],
    ["Organic India (India)","Certified organic, fair-trade certified, B-Corp certified. Transparent supply chain from farm to shelf."],
    ["Forest Essentials (India)","Luxury Ayurvedic brand — handmade, natural, sustainable sourcing, zero synthetic chemicals. Premium sustainable positioning."],
  ], "Brand","Sustainable Brand Strategy"),
  blankLine(),

  h3("Sustainable Packaging"),
  infoBox("Definition:","Sustainable packaging is packaging that is designed and used in ways that are safe and healthy for individuals and communities throughout its lifecycle, meets market criteria for performance and cost, is sourced, manufactured, transported, and recycled using renewable energy, maximises use of renewable or recycled source materials, and is designed to optimise materials and energy."),
  blankLine(),
  para("Types of Sustainable Packaging:", { bold: true }),
  twoColTable([
    ["Biodegradable","Made from plant-based materials — breaks down naturally. E.g., Compostable bags from cornstarch."],
    ["Recyclable","Can be collected and processed into new products. E.g., PET bottles, aluminium cans, glass jars."],
    ["Reusable","Designed for multiple uses. E.g., Glass milk bottles (Aavin in Tamil Nadu), stainless steel containers."],
    ["Minimalist","Reduce total packaging material. E.g., Amazon's 'Frustration-Free' packaging — no excess plastic."],
    ["Plant-based/Mycelium","Made from agricultural waste or mycelium (mushroom roots). E.g., Ecovative Design packaging."],
    ["Recycled Content","Contains post-consumer recycled material. E.g., Coca-Cola's bottles with 50% recycled PET."],
  ], "Type","Description"),
  blankLine(),
  para("Indian Packaging Regulations:", { bold: true }),
  bullet("Plastic Waste Management Rules 2016 (amended 2021, 2022): Ban on single-use plastics from July 2022"),
  bullet("Extended Producer Responsibility (EPR): Producers must collect and recycle a percentage of plastic packaging they use"),
  bullet("Bureau of Indian Standards (BIS): Standards for compostable and biodegradable packaging"),
  blankLine(),

  h2("4.4 Sustainable Pricing Decisions"),
  infoBox("Challenge:","Sustainable products often cost more to produce due to eco-friendly materials, ethical labour, and green processes. Pricing must balance recovery of higher costs with consumer price sensitivity."),
  blankLine(),
  twoColTable([
    ["Value-Based Pricing","Price based on perceived environmental and social value","Organic India herb teas — premium for certified organic and fair trade"],
    ["Life-Cycle Cost Pricing","Communicate total cost over product life (lower usage costs offset higher purchase price)","LED bulbs — 5x price but 10x longer life and 80% less electricity"],
    ["Premium Pricing","Sustainable luxury segment — eco + exclusivity","Forest Essentials, Khadi products"],
    ["Competitive Pricing with Sustainability Story","Match competitors but differentiate on sustainability narrative","Surf Excel 'quick wash' — same price but eco-positioned (saves water)"],
    ["Subsidised/Supported Pricing","Government supports green pricing","EV subsidies under FAME India Scheme — ₹1.5 lakh subsidy"],
  ], "Pricing Strategy","Explanation and Example"),
  blankLine(),

  h2("4.5 Sustainable Marketing Communication"),
  infoBox("Definition:","Sustainable marketing communication involves promoting products and brands in ways that are honest, transparent, and focused on environmental and social benefits — without making false or exaggerated eco-claims."),
  blankLine(),
  para("Key Principles:", { bold: true }),
  bullet("Truthfulness — claims must be factually accurate and verifiable"),
  bullet("Relevance — eco-claims should be relevant to the product category"),
  bullet("Specificity — avoid vague terms like 'eco-friendly' or 'green' without supporting evidence"),
  bullet("Transparency — disclose environmental trade-offs, not just benefits"),
  bullet("Empowerment — educate consumers to make informed choices"),
  blankLine(),
  para("Sustainable Promotion Mix Elements:", { bold: true }),
  twoColTable([
    ["Advertising","Purpose-driven ads focusing on social/environmental mission. E.g., Ariel's 'See Equal' campaign on gender equality."],
    ["Public Relations","Media coverage of sustainability initiatives. E.g., Tata's sustainability report launch."],
    ["Digital Marketing","Eco-storytelling on social media; influencer partnerships with sustainability advocates."],
    ["Cause-Related Marketing","Linking purchases to social/environmental cause. E.g., 'Buy one, plant one tree' (Big Bazaar Green campaign)."],
    ["Eco-Labels","Third-party certification signals (BEE star, FSSAI organic, Rainforest Alliance, FSC)."],
  ], "Promotion Tool","Sustainability Application"),
  blankLine(),

  h2("4.6 Sustainable Supply Chain — HIGH PRIORITY"),
  infoBox("Definition:","A sustainable supply chain is one that manages the flow of goods, services, and information from raw material origin to final customer in a way that is environmentally sound, socially responsible, and economically viable — minimising ecological footprint and maximising social value at every step."),
  blankLine(),
  para("KEY COMPONENTS OF SUSTAINABLE SUPPLY CHAIN:", { bold: true }),
  twoColTable([
    ["Sustainable Sourcing","Procure from suppliers meeting environmental and social standards. E.g., Certifications: Rainforest Alliance, FSC (forestry), SA8000 (labour)."],
    ["Green Manufacturing","Energy-efficient production, waste minimisation, water recycling, use of renewable energy."],
    ["Green Logistics","Route optimisation to reduce fuel, electric delivery vehicles, consolidated shipments, reverse logistics (take-back programmes)."],
    ["Supplier Auditing","Regular assessment of Tier-1, 2, and 3 suppliers against sustainability criteria."],
    ["Reverse Logistics","Systems to handle product returns, recycling, and end-of-life disposal. E.g., HP cartridge return, Nokia mobile recycling."],
    ["Transparency","Full supply chain visibility — block-chain technology increasingly used (e.g., Walmart food traceability)."],
  ], "Component","Explanation"),
  blankLine(),
  para("SUSTAINABLE SUPPLY CHAIN DIAGRAM (Draw this in exam):", { bold: true }),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1560, 1560, 1560, 1560, 1560, 1560], rows: [
    new TableRow({ children: [
      ["Raw Material\n(Sustainable\nSourcing)","Green\nManufacturing","Green\nLogistics\n& Transport","Eco-Retail &\nDistribution","Consumer\nUse Phase","Reverse\nLogistics\n(Recycle)"]
        .map((t, i) => new TableCell({ borders, margins: { top: 80, bottom: 80, left: 60, right: 60 }, shading: { fill: ["1F3864","2E75B6","1E6B2E","BF8F00","C00000","5B2C6F"][i], type: ShadingType.CLEAR }, width: { size: 1560, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: t, font: "Arial", size: 18, bold: true, color: "FFFFFF" })] })] }))
    ]})
  ]}),
  blankLine(),
  para("Arrows: Each stage links to the next with sustainability criteria. Reverse logistics loops back from Consumer to Raw Material.", { italics: true }),
  blankLine(),
  twoColTable([
    ["ITC (India)","e-Choupal links 4 million farmers directly — eliminates middlemen, ensures fair pricing, reduces food miles"],
    ["Amul (India)","Cooperative model — farmer-owned supply chain ensures farmer welfare; cold chain investment reduces spoilage"],
    ["Unilever (Global)","Sustainably sourced 100% of agricultural raw materials; zero-waste-to-landfill in manufacturing"],
    ["H&M (Global)","'Conscious Collection' — certified sustainable cotton; but faced criticism for greenwashing claims (shows need for transparency)"],
    ["Mahindra & Mahindra","EVs + green supply chain — promotes suppliers to adopt ISO 14001 environmental management"],
  ], "Company","Sustainable Supply Chain Practice"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT 5
// ═══════════════════════════════════════════════════════════════════
const unit5Content = [
  sectionDivider("UNIT 5: SUSTAINABILITY LEGAL FRAMEWORK IN INDIA"),
  alertBox("🎯 Unit 5 Exam Strategy", [
    "This is EXCLUSIVELY a 18-mark or 9+9 unit with no competition from other units",
    "Most likely: Legal Framework India (9) + Role of SM in Global Network (9)",
    "OR: Comprehensive legal framework overview (18)",
    "MUST PREPARE: Key Acts, leading cases, SEBI BRSR — these are high-scoring specific points",
  ], C.lightGold, C.gold),
  blankLine(),

  h2("5.1 Overview of India's Sustainability Legal Framework"),
  infoBox("Context:","India has one of the most comprehensive environmental legal frameworks in the developing world. However, enforcement gaps persist. For sustainability marketers, understanding this framework is essential for compliance, risk management, and identifying opportunities."),
  blankLine(),

  h3("Constitutional Provisions (Foundation)"),
  twoColTable([
    ["Article 48-A (DPSP)","State shall endeavour to protect and improve the environment and safeguard forests and wildlife"],
    ["Article 51-A(g) (Fundamental Duty)","Every citizen has duty to protect and improve natural environment including forests, lakes, rivers, and wildlife"],
    ["Article 21","Right to Life has been judicially expanded to include right to a clean and healthy environment"],
    ["Article 246","Parliament's power to legislate on environmental matters"],
  ], "Constitutional Provision","Sustainability Relevance"),
  blankLine(),

  h3("Key Environmental Legislation — HIGH EXAM PRIORITY"),
  threeColTable([
    ["Environment (Protection) Act, 1986","Umbrella legislation — empowers Central Government to take all measures to protect environment. Enacted post Bhopal Gas Tragedy.","MoEF sets emission standards under this Act"],
    ["Water (Prevention and Control of Pollution) Act, 1974","Establishes Central and State Pollution Control Boards (CPCB/SPCB). Prohibits discharge of effluents beyond prescribed standards.","Ganga Action Plan enforcement"],
    ["Air (Prevention and Control of Pollution) Act, 1981","Controls air pollution; establishes air quality standards; applies to industrial units and vehicles.","BS-VI fuel norms enforcement"],
    ["Wildlife Protection Act, 1972","Protects wildlife; restricts trade in endangered species; establishes protected areas.","Companies cannot source from protected forests"],
    ["Forest Conservation Act, 1980","Prior government approval required for diversion of forest land for non-forest use.","Limits supply chain sourcing from forest areas"],
    ["Biological Diversity Act, 2002","Regulates access to biological resources; ensures benefit sharing with local communities.","Relevant to pharma and cosmetics companies sourcing natural ingredients"],
    ["E-Waste Management Rules, 2022","Producers, manufacturers, dealers responsible for collection and recycling of e-waste. EPR framework.","Mobile companies must take back old phones"],
    ["Plastic Waste Management Rules, 2016 (Amended 2022)","Bans single-use plastics from July 2022. EPR for plastic packaging producers.","FMCG companies must switch to alternative packaging"],
    ["Energy Conservation Act, 2001 (Amended 2022)","Bureau of Energy Efficiency (BEE) sets energy efficiency standards; mandatory BEE star labelling for appliances.","Appliance manufacturers must meet star rating standards"],
    ["National Green Tribunal Act, 2010","Establishes National Green Tribunal — specialised court for environmental cases. Fast-track resolution.","Companies can be penalised within 6 months"],
  ], "Legislation","Key Provision","Marketing Relevance"),
  blankLine(),

  h3("Corporate and Financial Regulations"),
  twoColTable([
    ["Companies Act, 2013 — Section 135","Corporate Social Responsibility (CSR) mandatory for companies with turnover >₹1,000 crore OR net profit >₹5 crore. Must spend 2% of average net profit on CSR."],
    ["SEBI BRSR (Business Responsibility and Sustainability Report)","Mandatory for top 1,000 listed companies from FY 2022-23. Requires reporting on 9 principles including environmental and social performance. India's equivalent of ESG reporting."],
    ["National Voluntary Guidelines (NVG) on Social, Environmental and Economic Responsibilities","Ministry of Corporate Affairs framework — 9 principles guiding businesses on responsible conduct including environmental protection."],
    ["Consumer Protection Act, 2019","Protects consumers from misleading eco-claims; greenwashing can be pursued as unfair trade practice."],
    ["Advertising Standards Council of India (ASCI)","Self-regulatory guidelines against misleading environmental claims in advertising."],
  ], "Regulation","Sustainability Provision"),
  blankLine(),

  h2("5.2 Leading Cases in Environmental Law (High Probability — Mention in Exam)"),
  threeColTable([
    ["M.C. Mehta v. Union of India (1987)","Supreme Court","Expanded Article 21 to include right to a clean environment. Led to relocation of polluting industries from Delhi. Established 'Polluter Pays Principle' in India."],
    ["Vellore Citizens Welfare Forum v. Union of India (1996)","Supreme Court","Adopted the Precautionary Principle and Sustainable Development as part of Indian law. Tanneries in Tamil Nadu were directed to install pollution control equipment or face closure."],
    ["Indian Council for Enviro-Legal Action v. Union of India (1996)","Supreme Court","'Absolute Liability' principle — industries involved in hazardous substances strictly liable without exception."],
    ["Sterlite Industries v. Union of India (2013, 2018)","Supreme Court / Madras HC","Vedanta's Sterlite copper smelter in Tuticorin closed for environmental violations. Demonstrates enforcement of pollution norms against large corporations."],
    ["Bhopal Gas Tragedy (1984)","Civil & Criminal","Union Carbide's Bhopal plant MIC gas leak — killed 15,000+. Led to EPA 1986, strict liability principles."],
    ["Research Foundation for Science v. Union of India (2005)","Supreme Court","Directed proper management of hazardous wastes; reinforced EPR principles."],
  ], "Case","Court","Key Principle / Impact"),
  blankLine(),
  para("EXAM TIP: In your answer, name at least 3 cases with their legal principles. This significantly differentiates your answer from generic responses.", { bold: true, color: C.accentRed }),
  blankLine(),

  h2("5.3 Extended Producer Responsibility (EPR) — KEY CONCEPT"),
  infoBox("Definition:","EPR is a policy approach under which producers are given significant responsibility — financial and/or physical — for the treatment or disposal of post-consumer products. EPR extends producer responsibility beyond the factory gate to the end of product life."),
  blankLine(),
  twoColTable([
    ["Plastic Waste EPR","Brands must collect and recycle plastic equivalent to what they use. Target: 100% by 2025 under PWM Rules 2022."],
    ["E-Waste EPR","Electronics companies must collect e-waste through PROs (Producer Responsibility Organisations). 60% collection target in FY24."],
    ["Battery EPR","Battery manufacturers must collect and recycle used batteries. Battery Waste Management Rules 2022."],
    ["Tyre EPR","Tyre manufacturers must collect and retreading/recycle used tyres."],
  ], "EPR Category","India Status"),
  blankLine(),

  h2("5.4 Role of Sustainable Marketing in the Global Network"),
  infoBox("Context:","In an interconnected global economy, sustainability marketing operates across borders — guided by international agreements, global supply chains, and multinational regulatory frameworks."),
  blankLine(),
  para("KEY GLOBAL FRAMEWORKS RELEVANT TO SM:", { bold: true }),
  twoColTable([
    ["Paris Agreement (2015)","195 countries committed to limit global warming to 1.5°C. India: Net zero by 2070; 500 GW renewable energy by 2030."],
    ["UN SDGs (2015-2030)","17 goals guiding corporate and government action globally. SDG 12 directly guides sustainable consumption."],
    ["Basel Convention","Controls transboundary movement of hazardous wastes — impacts supply chain decisions."],
    ["CITES","Convention on International Trade in Endangered Species — restricts trade in products derived from endangered species."],
    ["ISO 14001","International standard for Environmental Management Systems — widely adopted by global supply chain companies."],
    ["GRI Standards","Global Reporting Initiative — most widely used framework for sustainability reporting (100+ countries)."],
    ["EU Green Deal / CSRD","Europe's Corporate Sustainability Reporting Directive — affects all companies selling in EU market, including Indian exporters."],
  ], "Framework","India/Marketing Relevance"),
  blankLine(),
  para("HOW INDIA CONNECTS TO GLOBAL SUSTAINABILITY NETWORK:", { bold: true }),
  bullet("Indian exports to EU now face CBAM (Carbon Border Adjustment Mechanism) — carbon tax on imported goods from 2026"),
  bullet("Indian garment exporters must meet EU sustainability standards (Social Compliance, organic certification)"),
  bullet("Indian IT companies like Infosys, Wipro, TCS follow GRI reporting to attract global ESG investors"),
  bullet("Indian pharma companies must meet environmental standards for export to US/EU markets"),
  bullet("Make in India + PM Gati Shakti — government incentives for green manufacturing and green exports"),
  blankLine(),

  h2("★ MODEL ANSWER: 18-Mark — Legal Framework for Sustainability in India"),
  alertBox("Question:", "Give an overview of the legal framework for sustainability marketing in India. Discuss leading cases and recent developments. (18 marks)"),
  blankLine(),
  infoBox("INTRODUCTION:",
    "India's sustainability legal framework has evolved over five decades from reactive pollution control to proactive sustainability governance. Driven by constitutional mandates, judicial activism, and international commitments, India has developed one of the most comprehensive environmental regulatory systems among emerging economies. For sustainability marketers, this framework creates both compliance obligations and strategic opportunities."),
  blankLine(),
  para("CONSTITUTIONAL FOUNDATION:", { bold: true }),
  para("India's Constitution provides the bedrock for sustainability regulation. Article 48-A (Directive Principle) mandates the State to protect the environment. Article 51-A(g) makes it a Fundamental Duty of citizens to protect nature. Most significantly, the Supreme Court in M.C. Mehta v. Union of India (1987) expanded the fundamental Right to Life (Article 21) to encompass the right to a clean and healthy environment — making environmental protection a justiciable fundamental right."),
  blankLine(),
  para("KEY LEGISLATION (Organised by Area):", { bold: true }),
  para("A. Pollution Control Laws: Environment (Protection) Act 1986 — the umbrella law; Water Act 1974; Air Act 1981. These establish the Central Pollution Control Board (CPCB) and State Pollution Control Boards (SPCBs) which set and enforce standards."),
  para("B. Resource Conservation Laws: Forest Conservation Act 1980 (prior approval for forest diversion); Wildlife Protection Act 1972; Biological Diversity Act 2002 (regulates bio-resource access and ensures benefit sharing)."),
  para("C. Waste Management Laws: E-Waste Management Rules 2022 (EPR model); Plastic Waste Management Rules 2016/2022 (ban on single-use plastics; EPR for packaging); Battery Waste Management Rules 2022."),
  para("D. Energy Laws: Energy Conservation Act 2001 (amended 2022) — BEE star ratings; promotes energy efficiency; now includes carbon credits framework."),
  para("E. Corporate Accountability: Companies Act 2013 Section 135 — mandatory CSR spending (2% of net profit). SEBI BRSR — mandatory ESG-style reporting for top 1,000 listed companies from FY2023."),
  blankLine(),
  para("LANDMARK JUDICIAL DEVELOPMENTS:", { bold: true }),
  numbered("M.C. Mehta v. Union of India (1987): Supreme Court's most impactful environmental ruling. Established 'Polluter Pays Principle'. Ordered relocation of 168 polluting industries from Delhi NCR."),
  numbered("Vellore Citizens Welfare Forum v. Union of India (1996): Adopted Precautionary Principle — 'when in doubt about environmental harm, err on the side of caution'. Led to closure of tanneries causing Palar river pollution in Tamil Nadu."),
  numbered("Sterlite Copper (2018): Vedanta's copper smelter permanently shut by Madras High Court and Tamil Nadu government after 13 deaths in protests against pollution — demonstrates strong judicial and public enforcement."),
  numbered("National Green Tribunal (NGT): Established under NGT Act 2010 — specialised fast-track court for environmental cases. Has issued over 35,000 orders; imposed ₹3,500 crore in environmental compensation."),
  blankLine(),
  para("RECENT DEVELOPMENTS (2020-2025):", { bold: true }),
  numbered("SEBI BRSR (2022): Mandatory for top 1,000 listed companies. Requires detailed ESG disclosures across 9 principles — marks India's transition to global sustainability reporting standards."),
  numbered("Single-Use Plastic Ban (July 2022): India banned 19 categories of single-use plastics — straws, cutlery, ear buds. Major disruption for packaging industry, creating opportunity for alternative packaging companies."),
  numbered("Green Hydrogen Mission (2023): ₹19,744 crore investment to produce 5 MMTPA green hydrogen by 2030. Opens new marketing opportunities for clean energy companies."),
  numbered("Carbon Credit Trading Scheme (2023): India's first carbon market under amended Energy Conservation Act — allows companies to trade carbon credits, incentivising emission reductions."),
  numbered("EU CBAM Impact (2026): India's steel, cement, aluminium exports to EU will face carbon tax, forcing Indian industry to decarbonise to remain competitive."),
  blankLine(),
  infoBox("CONCLUSION:",
    "India's sustainability legal framework has matured from reactive pollution control to strategic sustainable development governance. The combination of strong legislation, judicial activism through NGT and Supreme Court, mandatory corporate reporting (BRSR), and international alignment (SDGs, Paris Agreement) creates a robust ecosystem for sustainable marketing. Companies that proactively align with this framework — rather than merely complying — gain competitive advantage, investor confidence, and consumer trust in an increasingly sustainability-scrutinised marketplace."),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// TOP 25 QUESTIONS
// ═══════════════════════════════════════════════════════════════════
const top25QContent = [
  sectionDivider("TOP 25 MOST LIKELY EXAMINATION QUESTIONS"),
  alertBox("How to Use This Section", "These questions are ranked by probability based on PYQ analysis. Prepare full answers for all ⭐⭐⭐⭐⭐ questions. Know key points for ⭐⭐⭐⭐ questions.", C.lightBlue, C.midBlue),
  blankLine(),
  h2("UNIT 1 — Top Questions"),
  twoColTable([
    ["⭐⭐⭐⭐⭐ CONFIRMED PYQ","Define the Triple Bottom Line (TBL) concept and explain its significance in modern business. (9)"],
    ["⭐⭐⭐⭐⭐ CONFIRMED PYQ","Explain the concept of Sustainability Marketing and its pillars. (9)"],
    ["⭐⭐⭐⭐⭐","How did sustainability marketing evolve? Explain the stages of evolution. (9)"],
    ["⭐⭐⭐⭐","Explain the 17 SDGs and their linkage to sustainability marketing. (9)"],
    ["⭐⭐⭐⭐","Discuss sustainability and profitability — are they complementary or contradictory? (9)"],
    ["⭐⭐⭐","Explain the role of ethical decision making in sustainability marketing. (9)"],
  ], "Priority","Question"),
  blankLine(),
  h2("UNIT 2 — Top Questions"),
  twoColTable([
    ["⭐⭐⭐⭐⭐ CONFIRMED PYQ","Give two examples of Indian companies that have integrated sustainability. What made them successful? (18)"],
    ["⭐⭐⭐⭐⭐ CONFIRMED PYQ","Explain the possible ways to segment the market based on sustainability. (9)"],
    ["⭐⭐⭐⭐","Explain the concept of Sustainable Marketing Mix and its components. (9)"],
    ["⭐⭐⭐⭐","What is a Holistic Approach to Sustainability Marketing? (9)"],
    ["⭐⭐⭐","Discuss sustainable targeting and positioning strategies with examples. (9)"],
  ], "Priority","Question"),
  blankLine(),
  h2("UNIT 3 — Top Questions"),
  twoColTable([
    ["⭐⭐⭐⭐⭐ CONFIRMED PYQ","Describe Attitude-Behaviour Inconsistency in sustainable buying decisions with theory and examples. (18)"],
    ["⭐⭐⭐⭐","Explain the dimensions of sustainable consumer behaviour. (9)"],
    ["⭐⭐⭐⭐","What are the motives for adopting sustainable consumer behaviour? (9)"],
    ["⭐⭐⭐","Explain mindful and responsible consumption with examples. (9)"],
    ["⭐⭐⭐","Discuss environmental consciousness and its role in sustainable buying. (9)"],
  ], "Priority","Question"),
  blankLine(),
  h2("UNIT 4 — Top Questions"),
  twoColTable([
    ["⭐⭐⭐⭐⭐","Explain the 3 R's (Reduce, Reuse, Recycle) in the context of sustainability marketing. (9)"],
    ["⭐⭐⭐⭐⭐","Discuss sustainable branding and packaging with examples. (9)"],
    ["⭐⭐⭐⭐","Explain sustainable supply chain management and its components. (9)"],
    ["⭐⭐⭐⭐","Discuss sustainable pricing decisions and strategies. (9)"],
    ["⭐⭐⭐","What is sustainable marketing communication? What are the principles of eco-advertising? (9)"],
  ], "Priority","Question"),
  blankLine(),
  h2("UNIT 5 — Top Questions"),
  twoColTable([
    ["⭐⭐⭐⭐⭐","Give an overview of India's legal framework for sustainability. Discuss leading cases. (18)"],
    ["⭐⭐⭐⭐","Discuss the role of sustainability marketing in the global network. (9)"],
    ["⭐⭐⭐⭐","Explain Extended Producer Responsibility (EPR) in India with examples. (9)"],
    ["⭐⭐⭐","Discuss SEBI's BRSR and its significance for Indian companies. (9)"],
  ], "Priority","Question"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// TOP 50 KEYWORDS
// ═══════════════════════════════════════════════════════════════════
const keywordsContent = [
  sectionDivider("TOP 50 KEYWORDS AND DEFINITIONS"),
  alertBox("Exam Tip:", "Begin any answer by DEFINING the key term. Examiners reward precise definitions. Use 1-2 sentences max for definitions in intros.", C.lightBlue, C.midBlue),
  blankLine(),
  twoColTable([
    ["1. Sustainability","Meeting present needs without compromising future generations' ability to meet their own needs. (Brundtland, 1987)"],
    ["2. Sustainability Marketing","Building sustainable relationships with customers, society, and environment. (Belz & Peattie, 2012)"],
    ["3. Triple Bottom Line (TBL)","Framework expanding business performance to include People, Planet, and Profit. (Elkington, 1994)"],
    ["4. SDGs","17 Sustainable Development Goals adopted by 193 UN member states in 2015 for achieving sustainable development by 2030"],
    ["5. Greenwashing","Making false or misleading environmental claims to appear eco-friendly without genuine environmental commitment"],
    ["6. Circular Economy","Economic model that eliminates waste through reuse, repair, remanufacturing, and recycling — keeping materials in use as long as possible"],
    ["7. Green Gap","The persistent difference between consumers' positive environmental attitudes and their actual eco-friendly purchase behaviour"],
    ["8. Attitude-Behaviour Inconsistency","Consumers express pro-environmental attitudes but default to conventional, less sustainable purchasing behaviour"],
    ["9. LOHAS","Lifestyle of Health and Sustainability — market segment of highly eco-conscious consumers willing to pay premium for sustainable products"],
    ["10. Extended Producer Responsibility","Policy making producers financially/physically responsible for post-consumer waste from their products"],
    ["11. Life Cycle Assessment (LCA)","Systematic analysis of environmental impacts of a product across its entire life — from raw material to disposal"],
    ["12. Eco-labelling","Environmental certification on products communicating sustainability credentials to consumers (BEE, Organic India)"],
    ["13. Carbon Footprint","Total greenhouse gas emissions caused by an individual, organisation, product, or event (measured in CO2 equivalent)"],
    ["14. Carbon Neutral","Achieving net-zero carbon emissions by balancing emissions with equivalent carbon removal or offset"],
    ["15. ESG","Environmental, Social, and Governance — framework for evaluating corporate sustainability performance used by investors"],
    ["16. BRSR","Business Responsibility and Sustainability Report — SEBI-mandated ESG disclosure for top 1,000 listed Indian companies"],
    ["17. Precautionary Principle","When an action raises threats of harm, precautionary measures should be taken even without full scientific certainty"],
    ["18. Polluter Pays Principle","Those responsible for environmental pollution should bear the costs of managing and remedying the damage"],
    ["19. Green Marketing Mix","Adapting 4Ps (Product, Price, Place, Promotion) to incorporate sustainability objectives"],
    ["20. Sustainable Supply Chain","Managing flow of goods from origin to customer while minimising environmental impact and maximising social value"],
    ["21. Value-Action Gap","Another term for attitude-behaviour inconsistency — gap between environmental values and actual green purchasing"],
    ["22. Theory of Planned Behaviour","Ajzen's (1991) model: Behaviour is determined by Intentions shaped by Attitude, Subjective Norms, and Perceived Behavioural Control"],
    ["23. VBN Theory","Value-Belief-Norm Theory (Stern, 2000): Environmental values → beliefs → norms → pro-environmental behaviour"],
    ["24. Mindful Consumption","Being aware of consequences of consumption choices; buying only what is needed and using products fully"],
    ["25. Responsible Consumption","Deliberately choosing products that minimise harm and maximise social/environmental benefit"],
    ["26. Sustainable Branding","Building brand identity that genuinely reflects environmental and social commitments — backed by verifiable actions"],
    ["27. Reverse Logistics","Supply chain activities to handle product returns, reuse, recycling, and end-of-life disposal"],
    ["28. NGT","National Green Tribunal — India's specialised fast-track court for environmental cases, established 2010"],
    ["29. CPCB","Central Pollution Control Board — India's apex body for environmental quality standards under EPA 1986"],
    ["30. Green Bond","Financial instruments where proceeds are exclusively used for green projects (renewable energy, sustainable water, etc.)"],
    ["31. Biospheric Values","Values expressing care and concern for all living beings and the environment — strongly predict sustainable behaviour"],
    ["32. Social Norm","Unspoken rules about acceptable behaviour in a group — can drive or inhibit sustainable behaviour"],
    ["33. Holistic Sustainability Marketing","Integrating sustainability into ALL marketing activities: internal, integrated, relationship, and performance marketing"],
    ["34. Purpose-Driven Marketing","Marketing strategy built around a social/environmental mission beyond profit"],
    ["35. Fair Trade","System ensuring producers in developing countries receive fair prices, safe working conditions, and community development funds"],
    ["36. Organic","Products grown without synthetic pesticides, GMOs, artificial fertilisers — certified by third parties"],
    ["37. Carbon Credits","Tradeable certificates representing the right to emit 1 tonne of CO2 — part of cap-and-trade systems"],
    ["38. CBAM","Carbon Border Adjustment Mechanism — EU's carbon tax on imports from countries without carbon pricing (effective 2026)"],
    ["39. Paris Agreement","2015 international climate treaty — limit global temperature rise to 1.5°C; India: net zero by 2070"],
    ["40. Absolute Liability","Principle that enterprises engaged in hazardous activities are strictly liable without exceptions (Indian Council case)"],
    ["41. CSR (Companies Act)","Mandatory for companies above threshold: 2% of average net profit spent on CSR activities per Section 135"],
    ["42. B-Corp Certification","Global certification for companies meeting high standards of social and environmental performance (e.g., Patagonia, Organic India)"],
    ["43. ISO 14001","International standard for Environmental Management Systems — framework for controlling environmental impact"],
    ["44. BEE Star Rating","Bureau of Energy Efficiency's energy efficiency label — 1 to 5 stars on Indian electrical appliances"],
    ["45. GRI","Global Reporting Initiative — most widely used sustainability reporting framework globally"],
    ["46. Sustainable Positioning","Creating a distinct, credible sustainability-based image in the minds of target consumers"],
    ["47. Green Nudge","Subtle policy or design change making sustainable choice the default, without restricting options"],
    ["48. EPR (Plastic)","Under Plastic Waste Management Rules 2022 — brands must collect and recycle plastic equivalent to their use"],
    ["49. Biodegradable Packaging","Packaging that can be broken down by microorganisms into natural materials, reducing landfill waste"],
    ["50. Brundtland Report","'Our Common Future' (1987) — UN report defining sustainable development; foundation of global sustainability policy"],
  ], "Keyword","Definition"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// TOP 25 CASE STUDIES
// ═══════════════════════════════════════════════════════════════════
const casesContent = [
  sectionDivider("TOP 25 EXAMPLES AND CASE STUDIES"),
  alertBox("How to Use:", "Memorise 2-3 details about each case (what they did, result, SDG linked). Use INDIAN examples first in exam — examiners reward India-specific knowledge.", C.lightGold, C.gold),
  blankLine(),
  h2("Indian Cases"),
  twoColTable([
    ["1. ITC Limited","Triple Bottom Line champion. Carbon positive, water positive, waste positive. e-Choupal serves 4 million farmers. Classmate notebooks from sustainable paper. Best overall sustainability case in India."],
    ["2. Hindustan Unilever (HUL)","'Bright Future' sustainability programme. Lifebuoy handwashing campaign (1B people). Project Shakti — 135,000 women entrepreneurs. 100% recyclable packaging target by 2025."],
    ["3. Tata Group","Jamshedpur township as CSR model. Tata Steel's 100-year sustainability vision. Tata Motors (EVs — Nexon EV, Tiago EV). TCS and Infosys carbon neutrality."],
    ["4. Infosys","Carbon neutral since FY2020. 43% of energy from renewable sources. 3.5 million sq ft of LEED-certified offices. Invested ₹1,200 crore in sustainability by 2020."],
    ["5. Amul","Farmer-owned cooperative model — fair prices to 3.6 million dairy farmers (People). Cold chain infrastructure (longest in India). Recyclable packaging for dairy products."],
    ["6. Patanjali","Mass-market naturalness and Ayurveda positioning. 'Swadeshi' (Indian-made) branding. Affordable natural products for rural India. Disrupted conventional FMCG with sustainability narrative."],
    ["7. Organic India","Certified organic tulsi teas and herbs. Fair trade + B-Corp certified + organic certified. Transparent supply chain. Premium global positioning of Indian organic products."],
    ["8. Fabindia","Handcrafted goods preserving Indian artisan traditions. Supports 55,000 artisan families. Sustainable sourcing. Premium positioning based on craftsmanship + community."],
    ["9. Mahindra & Mahindra","'Rise for Good' sustainability framework. Tractor to EV transition (e2oPlus, BE6 EV). Suppliers encouraged to adopt ISO 14001. Carbon neutrality target by 2040."],
    ["10. Big Bazaar / Future Group","Green store initiatives, LED lighting, energy monitoring. 'Give Back' programme allowing old product returns. Green packaging initiative — reduced plastic by 30%."],
    ["11. India's LED Programme (EESL)","Government case: 770 million LED bulbs distributed via UJALA programme. Price dropped from ₹350 to ₹70. India saves 38 billion kWh annually. Best example of overcoming Attitude-Behaviour Gap."],
    ["12. FAME India Scheme","Government subsidy of ₹1.5 lakh on EVs — removes price barrier for EV adoption. By 2024: 1 million+ electric 2-wheelers sold annually."],
  ], "Company/Case","Key Sustainability Facts"),
  blankLine(),
  h2("Global Cases"),
  twoColTable([
    ["13. Patagonia (USA)","'Don't Buy This Jacket' campaign — asked consumers to buy less. 'Worn Wear' repair programme. 1% for the Planet — donates 1% revenue to environmental causes. Sales increased 40%."],
    ["14. Tesla (USA)","EV as aspirational, premium product — changed perception of sustainability from 'sacrifice' to 'upgrade'. Market cap exceeded Toyota, Ford combined in 2021. Best practice: sustainability as innovation."],
    ["15. Unilever (UK/Netherlands)","Sustainable Living Brands (SLBs) grew 69% faster than rest of portfolio. USLP framework. Paul Polman — ex-CEO who abandoned quarterly profit guidance to focus on sustainability."],
    ["16. IKEA (Sweden)","'Circular IKEA' — buy-back, refurbishment, resale programme. Aims to use 100% renewable and recycled materials by 2030. Democratic design + sustainability = affordable eco-products."],
    ["17. Volkswagen Dieselgate (Anti-case)","Installed 'defeat devices' in 11 million diesel cars to cheat emission tests. Greenwashing scandal. ₹25+ billion in fines. Best example of why greenwashing is catastrophic for brands."],
    ["18. The Body Shop (UK)","First cosmetics company to campaign 'Against Animal Testing'. Community fair trade sourcing from 22 countries. Founded on ethical beauty principles."],
    ["19. Walmart (USA)","Sustainability Index for all 100,000+ suppliers. 'Project Gigaton' — reduce 1 billion tonnes of emissions from supply chain by 2030. Proof that large retailers can drive supply chain sustainability."],
    ["20. Nike (USA)","'Move to Zero' initiative — zero carbon and zero waste. Circular product design: Nike Grind — worn soles recycled into sports courts. Used in 450 million pairs of shoes."],
    ["21. H&M (Sweden)","'Conscious Collection' with certified sustainable cotton — but sued in Netherlands for greenwashing claims (2022). Negative example: sustainability claims must be backed by evidence."],
    ["22. Danone (France)","First Fortune 500 company to become B-Corp certified. 'One Planet, One Health' mission. Merged purpose with profit — SDG alignment in core strategy."],
    ["23. Amazon","'Climate Pledge' — net zero by 2040, 10 years ahead of Paris. Ordered 100,000 electric delivery vans from Rivian. Counter-example: criticized for excessive packaging despite pledges."],
    ["24. Bhopal Gas Tragedy 1984","Union Carbide MIC gas leak — killed 15,000+. Led to EPA 1986. 'Absolute Liability' doctrine in Indian law. Cautionary case on corporate environmental negligence."],
    ["25. NGT — Yamuna Case (2015)","NGT imposed ₹50,000 fine per day on Delhi Government for failing to clean Yamuna. Demonstrates judicial enforcement power in India's sustainability framework."],
  ], "Case","Key Facts for Exam"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// ONE-DAY REVISION NOTES
// ═══════════════════════════════════════════════════════════════════
const revisionContent = [
  sectionDivider("ONE-DAY-BEFORE REVISION NOTES"),
  alertBox("⏰ Last Night Strategy:", [
    "Hours 1-2: Read Unit 1 revision + Unit 3 model answer (Attitude-Behaviour) — most likely questions",
    "Hour 3: Unit 4 (3R's + Supply Chain) + Unit 5 Legal Framework",
    "Hour 4: Unit 2 Indian company examples + 50 keywords scan",
    "Final 30 min: Read all model answer introductions and conclusions only",
  ], C.lightRed, C.accentRed),
  blankLine(),

  h2("UNIT 1 — 10 Must-Know Points"),
  numbered("Sustainability = Brundtland 1987 = meeting present needs without compromising future generations"),
  numbered("3 Ps of sustainability: People (Social), Planet (Environmental), Profit (Economic)"),
  numbered("17 SDGs adopted 2015; replace MDGs; target 2030. SDG 12 = Responsible Consumption (most relevant to SM)"),
  numbered("SM Definition (Belz & Peattie): Building sustainable relationships with customers, society, and natural environment"),
  numbered("5 Pillars: Consumer, Competitor, Societal, Environmental, Long-term Orientations"),
  numbered("Evolution: Pre-industrial → Industrial → Environmental Awakening (1960s) → Green Marketing (1980s) → SM (2000s)"),
  numbered("TBL = John Elkington 1994 = People + Planet + Profit"),
  numbered("TBL Significance: Risk management, investor attraction, BRSR compliance, brand building"),
  numbered("ITC = best TBL example (carbon positive, water positive, waste positive)"),
  numbered("Sustainability vs Profitability: Short-term cost ↑ but long-term competitive advantage, cost savings, premium pricing"),
  blankLine(),

  h2("UNIT 2 — 10 Must-Know Points"),
  numbered("Marketing Environment: PESTEL analysis applied to sustainability"),
  numbered("Segmentation bases for SM: Psychographic (eco-values), Behavioural (green buying), Demographic, Benefit-based"),
  numbered("Consumer segments: LOHAS (premium eco), Naturalites (health), Drifters (trendy), Conventionals (pragmatic), Unconcerned"),
  numbered("Positioning strategies: Eco-performance, Social Impact, Natural/Organic, Cost-Efficiency, Premium Ethical"),
  numbered("ITC case: e-Choupal (4 million farmers), carbon positive, Classmate notebooks"),
  numbered("HUL case: Lifebuoy (1B people), Project Shakti (135K women), 100% recyclable packaging by 2025"),
  numbered("Success factors for sustainable brands: Authenticity, Scale, Integration, Financial Logic"),
  numbered("Holistic SM = Internal + Integrated + Relationship + Societal/Performance marketing"),
  numbered("Sustainable Marketing Mix: eco-product + life-cycle pricing + green logistics + honest promotion"),
  numbered("Creating value through sustainability: innovation in products, cost reduction, new market segments"),
  blankLine(),

  h2("UNIT 3 — 10 Must-Know Points"),
  numbered("Attitude-Behaviour Inconsistency = Green Gap = Values-Action Gap — 40-80% positive attitude but only 5-10% buy green"),
  numbered("Theory of Planned Behaviour (Ajzen): Attitude + Subjective Norms + PBC → Intention → Behaviour"),
  numbered("VBN Theory (Stern): Values → Beliefs → Norms → Pro-environmental Behaviour"),
  numbered("Causes of gap: Price premium, availability, greenwashing scepticism, habit, temporal gap"),
  numbered("Solutions: Reduce price (FAME scheme), make default sustainable, social proof, eco-labelling, loyalty programmes"),
  numbered("India's LED programme = best gap-bridging example (₹350 → ₹70 LED price)"),
  numbered("5 Dimensions of SCB: Buying, Non-buying, Usage, Disposal, Advocacy"),
  numbered("Motives: Values-based, Health, Economic, Social/Normative, Legal, Altruistic"),
  numbered("Mindful = aware and intentional about consumption; Responsible = actively choosing sustainable options"),
  numbered("Environmental consciousness = Knowledge + Attitudes + Values + Behaviour (all 4 needed for action)"),
  blankLine(),

  h2("UNIT 4 — 10 Must-Know Points"),
  numbered("3 R's hierarchy: REDUCE (most important) > REUSE > RECYCLE"),
  numbered("Extended: Refuse, Repair, Rot (compost) — mention for extra marks"),
  numbered("Sustainable branding pillars: Authenticity, Transparency, Purpose, Consistency, Engagement"),
  numbered("Anti-greenwashing: Patagonia (authentic), Volkswagen (anti-case)"),
  numbered("Sustainable packaging types: Biodegradable, Recyclable, Reusable, Minimalist, Plant-based, Recycled content"),
  numbered("Plastic ban India: July 2022 — 19 categories banned; EPR mandatory"),
  numbered("Sustainable pricing: Value-based, Life-cycle cost, Premium, Subsidised (FAME for EVs)"),
  numbered("Supply chain: Sourcing → Manufacturing → Logistics → Retail → Use → Reverse logistics (draw this flow)"),
  numbered("ITC e-Choupal = best Indian supply chain sustainability example"),
  numbered("Reverse logistics examples: HP cartridge return, Nokia mobile recycling, IKEA buy-back"),
  blankLine(),

  h2("UNIT 5 — 10 Must-Know Points"),
  numbered("Constitutional base: Article 48-A (Directive), 51-A(g) (Duty), 21 (Right to life = right to clean environment)"),
  numbered("3 key cases: M.C. Mehta 1987 (Polluter Pays), Vellore 1996 (Precautionary Principle), Sterlite 2018 (enforcement)"),
  numbered("Key Acts: EPA 1986, Water Act 1974, Air Act 1981, Forest Act 1980, E-Waste Rules 2022, Plastic Waste Rules 2022"),
  numbered("Bhopal 1984 → EPA 1986: Always mention this cause-effect"),
  numbered("NGT (2010): Fast-track environmental court. 35,000+ orders. ₹3,500 cr environmental compensation."),
  numbered("Companies Act 2013 S.135: CSR mandatory — 2% net profit for companies above threshold"),
  numbered("SEBI BRSR: Mandatory for top 1,000 listed companies from FY2023 — India's ESG reporting framework"),
  numbered("EPR: Plastic, E-Waste, Battery, Tyre — producers must take back and recycle"),
  numbered("Global: Paris Agreement 2015, SDGs 2015, ISO 14001, GRI Standards, EU Green Deal"),
  numbered("CBAM (EU, 2026): Indian exporters face carbon tax unless they decarbonise — urgent strategic issue"),
  blankLine(),

  h2("QUICK REFERENCE — Diagrams to Draw in Exam"),
  para("Draw these diagrams in your answer sheet — each earns 2-3 marks:", { bold: true }),
  numbered("TBL Triangle: People (Blue) + Planet (Green) + Profit (Gold) — with bullet points in each"),
  numbered("Sustainable Supply Chain Flow: Raw Material → Green Manufacturing → Green Logistics → Eco-Retail → Consumer → Reverse Logistics"),
  numbered("3 R's Pyramid: Reduce (top/most important) → Reuse (middle) → Recycle (base)"),
  numbered("STP Process: Market → Segment → Select Target → Position sustainably → Market"),
  numbered("Attitude-Behaviour Gap: Large box 'Positive Attitude' → Arrow → Small box 'Actual Green Behaviour' — with gap marked and causes listed"),
  numbered("SM Pillars: 5-segment wheel with Consumer, Competitor, Societal, Environmental, Long-term"),
  pageBreak()
];

// ═══════════════════════════════════════════════════════════════════
// UNIT-WISE SUMMARY SHEETS
// ═══════════════════════════════════════════════════════════════════
const summaryContent = [
  sectionDivider("UNIT-WISE SUMMARY SHEETS"),
  blankLine(),

  h2("Unit 1 Summary — Introduction"),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 7560], rows: [
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "KEY CONCEPTS", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightBlue, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Sustainability (Brundtland) | SDGs (17, 2015–2030) | SM (Belz & Peattie) | TBL (Elkington, 1994) | Ethical Decision Making | Sustainability vs Profitability", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.midBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "PILLARS", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Consumer | Competitor | Societal | Environmental | Long-term", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "TBL", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightBlue, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "People (Social) + Planet (Environmental) + Profit (Economic) | Elkington 1994 | ITC is best example", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.midBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "EVOLUTION", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Pre-industrial → Industrial Era → Environmental Awakening (1960s) → Green Marketing (1980s) → SM (2000s)", font: "Arial", size: 20 })] })] })] })
  ]}),
  blankLine(),

  h2("Unit 2 Summary — Opportunities"),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 7560], rows: [
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.accentGreen, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "SEGMENTS", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGreen, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "LOHAS | Naturalites | Drifters | Conventionals | Unconcerned", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "POSITIONING", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Eco-Performance | Social Impact | Natural/Organic | Cost-Efficiency | Premium Ethical", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.accentGreen, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "CASES", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGreen, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "ITC (e-Choupal, carbon positive) | HUL (Lifebuoy, Shakti) | Fabindia (artisans) | Organic India (certified)", font: "Arial", size: 20 })] })] })] })
  ]}),
  blankLine(),

  h2("Unit 3 Summary — Consumer Behaviour"),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 7560], rows: [
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.accentRed, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "ATT-BEH GAP", font: "Arial", size: 18, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightRed, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "40-80% positive attitudes BUT only 5-10% buy green. Causes: Price, Availability, Scepticism, Habit, Temporal discounting", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.midBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "THEORIES", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "TPB (Ajzen): Attitude+Norms+PBC → Intention → Behaviour | VBN (Stern): Values→Beliefs→Norms→Behaviour", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.accentRed, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "SCB DIMS", font: "Arial", size: 18, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightRed, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Buying | Non-buying | Usage | Disposal | Advocacy", font: "Arial", size: 20 })] })] })] })
  ]}),
  blankLine(),

  h2("Unit 4 Summary — Marketing Mix"),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 7560], rows: [
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.gold, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "3 R's", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGold, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "REDUCE (most imp.) > REUSE > RECYCLE | Extended: Refuse, Repair, Rot", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.darkBlue, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "BRANDING", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Authentic + Transparent + Purpose-driven | Anti-example: VW Dieselgate | Indian: Fabindia, Forest Essentials", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: C.gold, type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "SUPPLY CHAIN", font: "Arial", size: 18, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.lightGold, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Sourcing → Mfg → Logistics → Retail → Use → Reverse Logistics | ITC e-Choupal is best Indian example", font: "Arial", size: 20 })] })] })] })
  ]}),
  blankLine(),

  h2("Unit 5 Summary — Legal Framework"),
  new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [1800, 7560], rows: [
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: "5B2C6F", type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "KEY ACTS", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: "EAD9F0", type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "EPA 1986 | Water Act 1974 | Air Act 1981 | Forest Act 1980 | E-Waste Rules 2022 | Plastic Ban 2022 | Energy Conservation Act 2001", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: "5B2C6F", type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "CASES", font: "Arial", size: 20, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: C.white, type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "M.C. Mehta 1987 (Polluter Pays) | Vellore 1996 (Precautionary Principle) | Sterlite 2018 (enforcement) | NGT 2010", font: "Arial", size: 20 })] })] })] }),
    new TableRow({ children: [ new TableCell({ borders, margins: cellMar, shading: { fill: "5B2C6F", type: ShadingType.CLEAR }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "RECENT", font: "Arial", size: 18, bold: true, color: C.white })] })] }), new TableCell({ borders, margins: cellMar, shading: { fill: "EAD9F0", type: ShadingType.CLEAR }, width: { size: 7560, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "BRSR (SEBI, 2023) | CSR 2% (Cos. Act 2013) | Carbon Credits (2023) | CBAM-EU (2026) | Green Hydrogen Mission", font: "Arial", size: 20 })] })] })] })
  ]}),
  blankLine(),

  alertBox("🏆 FINAL EXAM TIPS FOR 85+ MARKS", [
    "1. Always define key terms in your introduction — 2 marks guaranteed",
    "2. Always include at least 2 Indian examples per answer — examiners prefer India-specific answers",
    "3. Draw diagrams wherever possible (TBL, Supply Chain, 3R's Pyramid, STP) — 2-3 marks each",
    "4. Use sub-headings and numbering — makes answer structured and easier to mark",
    "5. Write conclusion in every answer — 1-2 marks easily gained",
    "6. Mention theorists' names: Brundtland (1987), Elkington (1994), Belz & Peattie (2012), Ajzen (1991), Stern (2000)",
    "7. For Unit 5 — NAME the Acts and their years; name at least 3 court cases with their legal principles",
    "8. For 18-mark questions — aim for 4-5 pages; 9-mark questions — 2-2.5 pages",
    "9. Attempt ALL questions — no negative marking",
    "10. The most important unit to prepare first: Unit 3 (Attitude-Behaviour — confirmed 18-marker)",
  ], C.lightGreen, C.accentGreen),
];

// ═══════════════════════════════════════════════════════════════════
// ASSEMBLE DOCUMENT
// ═══════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 36, bold: true, font: "Arial" }, paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 28, bold: true, font: "Arial" }, paragraph: { spacing: { before: 280, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 24, bold: true, font: "Arial" }, paragraph: { spacing: { before: 200, after: 60 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: { size: { width: 11906, height: 16838 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } }
    },
    children: [
      ...titlePageContent,
      ...examStrategyContent,
      ...unit1Content,
      ...unit2Content,
      ...unit3Content,
      ...unit4Content,
      ...unit5Content,
      ...top25QContent,
      ...keywordsContent,
      ...casesContent,
      ...revisionContent,
      ...summaryContent,
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/DU_SustainableMarketing_DSE43_StudyGuide.docx", buffer);
  console.log("Done!");
});
