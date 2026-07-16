const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  BorderStyle, Table, TableRow, TableCell, WidthType, ShadingType,
  convertInchesToTwip, LevelFormat,
} = require("docx");

const SHADE = "BDD7EE"; // light blue shading matching template
const BLACK = "000000";

function shadedHeading(text) {
  return new Paragraph({
    shading: { type: ShadingType.CLEAR, fill: SHADE, color: "auto" },
    spacing: { before: 200, after: 120 },
    children: [
      new TextRun({ text: text.toUpperCase(), bold: true, size: 22, font: "Calibri", color: BLACK }),
    ],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 60 },
    alignment: AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, size: 21, font: "Calibri" })],
  });
}

const noBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

function twoColBullets(leftItems, rightItems) {
  const maxLen = Math.max(leftItems.length, rightItems.length);
  const leftChildren = leftItems.map((t) => bullet(t));
  const rightChildren = rightItems.map((t) => bullet(t));
  return new Table({
    width: { size: 10800, type: WidthType.DXA },
    columnWidths: [5400, 5400],
    borders: noBorders,
    rows: [
      new TableRow({
        children: [
          new TableCell({ width: { size: 5400, type: WidthType.DXA }, children: leftChildren }),
          new TableCell({ width: { size: 5400, type: WidthType.DXA }, children: rightChildren }),
        ],
      }),
    ],
  });
}

function roleDateLine(role, dates) {
  return new Paragraph({
    spacing: { before: 100, after: 20 },
    tabStops: [{ type: "right", position: convertInchesToTwip(6.5) }],
    children: [
      new TextRun({ text: role, bold: true, size: 21, font: "Calibri" }),
      new TextRun({ text: dates ? `\t${dates}` : "", bold: true, size: 21, font: "Calibri" }),
    ],
  });
}

function orgLine(text) {
  return new Paragraph({
    spacing: { after: 40 },
    children: [new TextRun({ text, bold: true, size: 21, font: "Calibri" })],
  });
}

function italicPara(text) {
  return new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text, italics: true, size: 20, font: "Calibri" })],
  });
}

function bodyPara(text, bold = false) {
  return new Paragraph({
    spacing: { after: 100 },
    alignment: AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, size: 21, font: "Calibri", bold })],
  });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "●",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360, hanging: 260 } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 720, bottom: 720, left: 900, right: 900 },
        },
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "CHUKWUMA AKACHI BLESSING", bold: true, size: 26, font: "Calibri" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 120 },
          children: [
            new TextRun({ text: "Biomedical Engineer | Data Analyst | Technical Leader", bold: true, size: 21, font: "Calibri" }),
          ],
        }),
        new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 10, color: "2E9BD6" } },
          spacing: { after: 160 },
          children: [
            new TextRun({ text: "☎ ", size: 21, font: "Calibri", bold: true }),
            new TextRun({ text: "+234 906 352 3478", size: 21, font: "Calibri", bold: true }),
            new TextRun({ text: "   |   ✉ ", size: 21, font: "Calibri", bold: true }),
            new TextRun({ text: "chukwumablessing031@gmail.com", size: 21, font: "Calibri", bold: true }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 160 },
          children: [
            new TextRun({ text: "linkedin.com/in/chukwuma-akachi-blessing240  |  github.com/Akachi240", size: 20, font: "Calibri" }),
          ],
        }),

        // Professional Summary
        shadedHeading("Professional Summary"),
        bodyPara("Disciplined Biomedical Engineering graduate (4.16/5.00 CGPA) with demonstrated leadership, communication, and problem-solving capabilities. First female President of Department of Biomedical Engineering, managing 300+ stakeholders, coordinating national events, and driving process optimization through data-driven insights. Strong communicator with proven ability to translate complex technical concepts for diverse audiences. Committed to continuous professional development with active engagement in leadership roles, research initiatives, and collaborative technical projects. Seeking to deepen workplace intelligence, advance communication skills, and accelerate career readiness through intensive professional development."),

        // Core Competencies
        shadedHeading("Core Competencies"),
        twoColBullets(
          [
            "Professional Communication & Presence",
            "Active Listening & Feedback Integration",
            "Leadership & Stakeholder Management",
            "Adaptability & Problem-Solving",
            "Critical Thinking & Data Analysis",
            "Project Management & Coordination",
            "Public Speaking & Presentation",
            "Attention to Detail",
          ],
          [
            "Research & Technical Writing",
            "Digital Collaboration Tools (G Suite, MS Office)",
            "Time Management & Prioritization",
            "Emotional Intelligence",
            "Workflow Optimization & Process Design",
            "Quality Assurance & Data Integrity",
            "Python & Data Analytics",
            "Hardware Integration & Testing",
          ]
        ),

        // Education & Scholarships
        shadedHeading("Education & Scholarships"),

        roleDateLine("B.Eng. Biomedical Engineering", "Graduated: Nov 2025"),
        orgLine("University of Nigeria, Nsukka (UNN)"),
        bullet("Grade: Second Class Upper Division (4.16/5.00 CGPA)"),
        bullet("Academic Focus: Medical Instrumentation, Engineering Mathematics, and Bio-informatics"),

        roleDateLine("Data Analytics Scholar", "2026 – Present"),
        orgLine("Data Community Africa (DCA) x DataCamp"),

        roleDateLine("Grow with Google Scholar", "2026 – Present"),
        orgLine("She Code Africa"),

        // Leadership & Professional Experience
        shadedHeading("Leadership & Professional Experience"),

        orgLine("Department of Biomedical Engineering, UNN"),
        roleDateLine("President", "Apr 2025 – Feb 2026"),
        bullet("Served as first female President, managing communication and relationships with 300+ students and faculty through active listening and professional etiquette."),
        bullet("Demonstrated adaptability and decision-making under pressure by establishing new operational processes and protocols that ensured institutional compliance."),
        bullet("Applied critical thinking to design data collection workflows; analyzed feedback datasets to identify improvement opportunities and optimized departmental operations."),
        bullet("Coordinated national-level representation at the 7th NABETS National Conference, developing networking and professional branding skills while securing industry partnerships."),

        orgLine("National Association of Biomedical Engineering Technology Students (NABETS), UNN Chapter"),
        roleDateLine("President", ""),
        bullet("Led executive council through collaborative decision-making and transparent communication practices."),
        bullet("Designed and delivered professional development programmes, strengthening communication skills and fostering inclusive, respectful professional environments."),

        orgLine("Human Growth Foundation (HGF)"),
        roleDateLine("Volunteer Data Research Assistant", "Jan 2026 – Feb 2026"),
        bullet("Demonstrated attention to detail and commitment through rigorous auditing of 150+ medical professional records, resolving discrepancies to ensure data integrity."),
        bullet("Applied critical thinking and problem-solving to verify complex contact information against multiple authoritative sources in an independent, remote setting."),
        bullet("Managed high-volume QA tasks with discipline and accountability, delivering measurable quality improvements to organizational data."),

        orgLine("SheCode UNN"),
        roleDateLine("Technical Writer & Content Lead", "Sept 2024 – Present"),
        bullet("Developed professional writing and communication skills by translating complex technical concepts into clear, accessible materials for diverse audiences."),
        bullet("Designed and maintained structured reporting workflows, demonstrating time management and digital productivity across G Suite collaboration tools."),
        bullet("Applied research and data analysis skills to track engagement metrics and generate insights for content strategy optimization."),

        // Technical Projects
        shadedHeading("Technical Projects"),

        bodyPara("TENS Device & Web Application (Final Year Thesis) | 2025", true),
        bullet("Applied rigorous research and critical thinking to design a dual-mode Transcutaneous Electrical Nerve Stimulation device, demonstrating problem-solving under technical constraints."),
        bullet("Demonstrated attention to detail through circuit simulation in Proteus, ensuring safety and accuracy standards before hardware implementation."),
        bullet("Managed complex multi-stage project workflow: design → simulation → assembly → testing, reflecting project management and execution discipline."),
        bullet("Developed companion Progressive Web App to log and analyze testing data, integrating technical and communication skills to document results professionally."),

        bodyPara("Digital Stethoscope", true),
        bullet("Led independent research and design project for biomedical signal acquisition, demonstrating self-directed problem-solving and technical resourcefulness."),

        bodyPara("Circuitry & IoT Bootcamp (Co-Organizer) | UNN", true),
        bullet("Applied leadership and communication skills to partner with NIEEE and design a 4-week training programme bridging theory and practice."),
        bullet("Managed logistics for 50+ participants, demonstrating adaptability, attention to detail, and commitment to delivering structured professional learning experiences."),

        // Languages
        shadedHeading("Languages"),
        bullet("English: Proficient"),
        bullet("French: Basic"),
        bullet("Igbo: Basic"),

        new Paragraph({
          spacing: { before: 200 },
          children: [new TextRun({ text: "References available upon request", size: 20, font: "Calibri" })],
        }),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  require("fs").writeFileSync("./Chukwuma_Akachi_Blessing_Resume.docx", buf);
  console.log("✓ Resume generated successfully: Chukwuma_Akachi_Blessing_Resume.docx");
});
