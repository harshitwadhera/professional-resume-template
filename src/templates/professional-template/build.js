const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ExternalHyperlink,
  AlignmentType,
  BorderStyle,
  HorizontalPositionRelativeFrom,
  TextWrappingType,
  VerticalPositionRelativeFrom,
  WidthType,
  Table,
  TableRow,
  TableCell,
  VerticalAlign,
  ImageRun,
} = require("docx");
const fs = require("fs");
const path = require("path");
const { createIconRun, createIconRunFromFile } = require("../../lib/icons");
const {
  projectRoot,
  readResumeData,
  ensureDir,
  createTemplateOutputInfo,
  normalizeEducationEntries,
  createAvatarPlaceholder,
} = require("../shared");

const COLORS = {
  topStrip: "39455A",
  name: "33425A",
  role: "4D9AA2",
  summaryBg: "39455A",
  contactBg: "4D9AA2",
  white: "FFFFFF",
};

const PAGE_WIDTH = 12240;
const PAGE_HEIGHT = 15840;
const PAGE_MARGIN = 360;
const CONTENT_WIDTH = PAGE_WIDTH - PAGE_MARGIN * 2;
const PHOTO_SIZE = 165;
const TITLE_LEFT = 2550;
const SUMMARY_LEFT = 2550;
const BODY_LEFT = 8064;
const BODY_RIGHT = CONTENT_WIDTH - BODY_LEFT;
const CONTACT_COL_1 = 2880;
const CONTACT_COL_2 = 2880;
const CONTACT_COL_3 = 2880;
const CONTACT_COL_4 = CONTENT_WIDTH - CONTACT_COL_1 - CONTACT_COL_2 - CONTACT_COL_3;

const aiInnovationIconPath = path.join(projectRoot, "assets", "icon", "ai-platform-svgrepo-com.svg");
let resume = null;

function noBorders() {
  return {
    top: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
    bottom: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
    left: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
    right: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
    insideH: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
    insideV: { style: BorderStyle.NONE, size: 0, color: COLORS.white },
  };
}

function blank(after = 60, keepNext = false) {
  return new Paragraph({
    spacing: { before: 0, after },
    keepNext,
    children: [new TextRun("")],
  });
}

function titleLine(text, size, color, after, bold = false) {
  return new Paragraph({
    spacing: { before: 0, after },
    children: [
      new TextRun({
        text,
        size,
        color,
        bold,
        font: "Arial",
      }),
    ],
  });
}

function normalizeExternalUrl(url) {
  if (!url) {
    return "";
  }

  return /^https?:\/\//i.test(url) ? url : `https://${url}`;
}

async function buildTitleLinkParagraph(iconName, text) {
  const icon = await createIconRun(iconName, {
    size: 18,
    color: COLORS.role,
    strokeWidth: 2.1,
  });
  const link = normalizeExternalUrl(text);

  return new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { before: 8, after: 0 },
    children: [
      new ExternalHyperlink({
        link,
        children: [
          icon,
          new TextRun({
            text: `  ${text}`,
            size: 18,
            color: COLORS.role,
            font: "Arial",
            underline: {},
          }),
        ],
      }),
    ],
  });
}

function summaryParagraph(text) {
  return new Paragraph({
    spacing: { before: 0, after: 0 },
    alignment: AlignmentType.LEFT,
    children: [
      new TextRun({
        text,
        size: 18,
        bold: true,
        color: COLORS.white,
        font: "Arial",
      }),
    ],
  });
}

function labelParagraph(text, options = {}) {
  const {
    size = 16,
    color = COLORS.name,
    bold = false,
    after = 20,
    italics = false,
    font = "Arial",
    alignment = AlignmentType.LEFT,
  } = options;

  return new Paragraph({
    spacing: { before: 0, after },
    alignment,
    children: [
      new TextRun({
        text,
        size,
        color,
        bold,
        italics,
        font,
      }),
    ],
  });
}

function bulletParagraph(text, after = 14) {
  return new Paragraph({
    spacing: { before: 0, after },
    indent: { left: 220 },
    children: [
      new TextRun({
        text: "- ",
        size: 15,
        color: COLORS.name,
        font: "Arial",
      }),
      new TextRun({
        text,
        size: 15,
        color: COLORS.name,
        font: "Arial",
      }),
    ],
  });
}

function experienceBulletParagraph(text, after = 14) {
  return new Paragraph({
    spacing: { before: 0, after: 10 },
    indent: { left: 300, hanging: 180 },
    children: [
      new TextRun({
        text: "•",
        size: 18,
        color: COLORS.role,
        font: "Ubuntu",
      }),
      new TextRun({
        text: " ",
        size: 21,
        color: COLORS.name,
        font: "Ubuntu",
      }),
      new TextRun({
        text,
        size: 21,
        color: COLORS.name,
        font: "Ubuntu",
      }),
    ],
  });
}

function experienceTitleParagraph(text) {
  return new Paragraph({
    spacing: { before: 0, after: 8 },
    alignment: AlignmentType.LEFT,
    children: [
      new TextRun({
        text,
        size: 27,
        color: COLORS.name,
        bold: true,
        font: "Ubuntu",
      }),
    ],
  });
}

function experienceCompanyParagraph(text) {
  return new Paragraph({
    spacing: { before: 0, after: 2 },
    alignment: AlignmentType.LEFT,
    children: [
      new TextRun({
        text,
        size: 21,
        color: "6B8792",
        bold: false,
        font: "Ubuntu",
      }),
    ],
  });
}

async function createCircularPhoto() {
  return createAvatarPlaceholder({
    size: PHOTO_SIZE,
    backgroundColor: "EAF3F4",
    accentColor: COLORS.contactBg,
    borderColor: COLORS.contactBg,
    borderWidth: 8,
  });
}

function buildFloatingPhoto(photoPng) {
  return new Paragraph({
    spacing: { before: 685, after: 0 }, // ✅ push anchor down — match your title top margin
    children: [
      new ImageRun({
        type: "png",
        data: photoPng,
        transformation: { width: PHOTO_SIZE, height: PHOTO_SIZE },
        floating: {
          horizontalPosition: {
            relative: HorizontalPositionRelativeFrom.MARGIN,
            offset: 120,
          },
          verticalPosition: {
            relative: VerticalPositionRelativeFrom.PARAGRAPH,  // ✅ relative to anchor paragraph
            offset: 0,
          },
          wrap: {
            type: TextWrappingType.NONE,
          },
          allowOverlap: true,
        },
        altText: {
          title: resume.name,
          description: "Profile avatar placeholder",
          name: "profile-avatar",
        },
      }),
    ],
  });
}

async function buildTitleBlock() {
  const displayRole = resume.role.split(",")[0].trim();
  const linkedin = resume.contact.find((item) => item.tag === "LINK")?.value || "";
  const titleRightWidth = 2650;
  const titleLeftWidth = CONTENT_WIDTH - titleRightWidth;

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [titleLeftWidth, titleRightWidth],
    borders: noBorders(),
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: titleLeftWidth, type: WidthType.DXA },
            verticalAlign: VerticalAlign.TOP,
            borders: noBorders(),
            margins: { top: 185, right: 120, bottom: 10, left: TITLE_LEFT },
            children: [
              titleLine(resume.name, 48, COLORS.name, 12),
              titleLine(displayRole, 22, COLORS.role, 0),
            ],
          }),
          new TableCell({
            width: { size: titleRightWidth, type: WidthType.DXA },
            verticalAlign: VerticalAlign.TOP,
            borders: noBorders(),
            margins: { top: 200, right: 40, bottom: 10, left: 40 },
            children: linkedin ? [await buildTitleLinkParagraph("linkedin", linkedin)] : [blank(0)],
          }),
        ],
      }),
    ],
  });
}

function buildSummaryBlock() {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [CONTENT_WIDTH],
    borders: noBorders(),
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: noBorders(),
            shading: { fill: COLORS.summaryBg, color: "auto" },
            margins: { top: 110, right: 220, bottom: 110, left: SUMMARY_LEFT },
            children: [summaryParagraph(resume.summary)],
          }),
        ],
      }),
    ],
  });
}

async function buildContactParagraph(iconName, text) {
  const icon = await createIconRun(iconName, {
    size: 18,
    color: COLORS.white,
    strokeWidth: 2.2,
  });

  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 0 },
    children: [
      icon,
      new TextRun({
        text: `  ${text}`,
        bold: true,
        size: 16,
        position: 5,
        color: COLORS.white,
        font: "Arial",
      }),
    ],
  });
}

async function buildContactBar() {
  const email = resume.contact.find((item) => item.tag === "MAIL")?.value || "";
  const phone = resume.contact.find((item) => item.tag === "CALL")?.value || "";
  const location = resume.contact.find((item) => item.tag === "LOCATION")?.value || "";
  const github = resume.contact.find((item) => item.tag === "GIT")?.value || "";

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [CONTACT_COL_1, CONTACT_COL_2, CONTACT_COL_3, CONTACT_COL_4],
    borders: noBorders(),
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: CONTACT_COL_1, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            borders: noBorders(),
            shading: { fill: COLORS.contactBg, color: "auto" },
            margins: { top: 72, right: 20, bottom: 72, left: 20 },
            children: [await buildContactParagraph("mail", email)],
          }),
          new TableCell({
            width: { size: CONTACT_COL_2, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            borders: noBorders(),
            shading: { fill: COLORS.contactBg, color: "auto" },
            margins: { top: 72, right: 20, bottom: 72, left: 20 },
            children: [await buildContactParagraph("smartphone", phone)],
          }),
          new TableCell({
            width: { size: CONTACT_COL_3, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            borders: noBorders(),
            shading: { fill: COLORS.contactBg, color: "auto" },
            margins: { top: 72, right: 20, bottom: 72, left: 20 },
            children: [await buildContactParagraph("map-pin", location)],
          }),
          new TableCell({
            width: { size: CONTACT_COL_4, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            borders: noBorders(),
            shading: { fill: COLORS.contactBg, color: "auto" },
            margins: { top: 72, right: 20, bottom: 72, left: 20 },
            children: github ? [await buildContactParagraph("github", github)] : [blank(0)],
          }),
        ],
      }),
    ],
  });
}

async function buildSectionHeader(iconName, title, options = {}) {
  const { keepNext = false } = options;
  const displayTitle = title.toUpperCase();
  const icon = await createIconRun(iconName, {
    size: 18,
    color: COLORS.role,
    strokeWidth: 2.1,
  });

  return new Paragraph({
    spacing: { before: 0, after: 90 },
    keepNext,
    border: {
      bottom: {
        style: BorderStyle.SINGLE,
        size: 6,
        color: COLORS.role,
        space: 2,
      },
    },
    children: [
      icon,
      new TextRun({
        text: `  ${displayTitle}`,
        bold: true,
        size: 22,
        color: COLORS.name,
        font: "Arial",
      }),
    ],
  });
}

async function buildAiInnovationHeader() {
  const icon = await createIconRunFromFile(aiInnovationIconPath, {
    size: 18,
    title: "ai innovation icon",
  });
  const displayTitle = "AI & INNOVATION".toUpperCase();

  return new Paragraph({
    spacing: { before: 0, after: 90 },
    border: {
      bottom: {
        style: BorderStyle.SINGLE,
        size: 6,
        color: COLORS.role,
        space: 2,
      },
    },
    children: [
      icon,
      new TextRun({
        text: `  ${displayTitle}`,
        bold: true,
        size: 22,
        color: COLORS.name,
        font: "Arial",
      }),
    ],
  });
}

function buildExperienceItem(job) {
  return [
    experienceTitleParagraph(job.title),
    experienceCompanyParagraph(job.company),
    labelParagraph(`${job.dates} | ${job.location}`, {
      size: 18,
      color: "6E7785",
      italics: true,
      after: 14,
      font: "Ubuntu",
    }),
    ...job.bullets.map((item) => experienceBulletParagraph(item)),
    blank(40),
  ];
}

function buildEducationItem(entry) {
  const lines = [];

  if (entry.degree) {
    lines.push(experienceTitleParagraph(entry.degree));
  }

  if (entry.institution) {
    lines.push(experienceCompanyParagraph(entry.institution));
  }

  if (entry.dates || entry.location) {
    lines.push(
      labelParagraph([entry.dates, entry.location].filter(Boolean).join(" | "), {
        size: 21,
        color: "6E7785",
        italics: true,
        after: 0,
      }),
    );
  }

  return [...lines, blank(30)];
}

function buildSkillCategoryBlock(category) {
  return new Table({
    width: { size: BODY_RIGHT - 60, type: WidthType.DXA },
    columnWidths: [BODY_RIGHT - 60],
    indent: { size: 150, type: WidthType.DXA },
    borders: noBorders(),
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: noBorders(),
            shading: { fill: "EEF5F6", color: "auto" },
            margins: { top: 110, right: 120, bottom: 110, left: 120 },
            children: [
              labelParagraph(category.label.toUpperCase(), {
                size: 14,
                color: COLORS.role,
                bold: true,
                after: 20,
                alignment: AlignmentType.CENTER,
              }),
              labelParagraph(category.value, {
                size: 21,
                color: COLORS.name,
                after: 0,
                font: "Ubuntu",
                alignment: AlignmentType.CENTER,
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function normalizeSidebarListItem(item) {
  if (typeof item === "string") {
    const [title, ...detailParts] = item.split(" - ");

    return {
      title,
      details: detailParts.join(" - "),
    };
  }

  if (item && typeof item === "object") {
    return {
      title: item.title || "",
      details: item.details || "",
    };
  }

  return {
    title: "",
    details: "",
  };
}

function buildSidebarListItem(item, options = {}) {
  const { keepNext = false } = options;
  const { title, details } = normalizeSidebarListItem(item);

  return new Paragraph({
    spacing: { before: 0, after: 18 },
    indent: { left: 180 },
    keepNext,
    children: [
      new TextRun({
        text: "- ",
        size: 14,
        color: COLORS.name,
        font: "Arial",
      }),
      new TextRun({
        text: title,
        size: 21,
        color: COLORS.name,
        bold: true,
        font: "Ubuntu",
      }),
      ...(details
        ? [
            new TextRun({
              text: ` - ${details}`,
              size: 21,
              color: COLORS.name,
              font: "Ubuntu",
            }),
          ]
        : []),
    ],
  });
}

function buildSidebarTextItem(text, options = {}) {
  const { keepNext = false } = options;
  return new Paragraph({
    spacing: { before: 0, after: 18 },
    indent: { left: 180 },
    keepNext,
    children: [
      new TextRun({
        text: "- ",
        size: 14,
        color: COLORS.name,
        font: "Arial",
      }),
      new TextRun({
        text,
        size: 21,
        color: COLORS.name,
        font: "Ubuntu",
      }),
    ],
  });
}

async function buildBodySection() {
  const experienceHeader = await buildSectionHeader("briefcase", "WORK EXPERIENCE");
  const educationHeader = await buildSectionHeader("book-open", "EDUCATION");
  const aiInnovationHeader = await buildAiInnovationHeader();
  const volunteerHeader = await buildSectionHeader("heart", "VOLUNTEER EXPERIENCE");
  const skillsHeader = await buildSectionHeader("cpu", "SKILLS");
  const awardsHeader = await buildSectionHeader("award", "AWARDS & CERTIFICATIONS", { keepNext: true });
  const skillCategories = resume.skillCategories || [];
  const aiInnovation = resume.aiInnovation || [];
  const awards = resume.certificationsAwards || [];
  const volunteerExperience = resume.volunteerExperience || [];
  const educationEntries = normalizeEducationEntries(resume.education);

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [BODY_LEFT, BODY_RIGHT],
    borders: noBorders(),
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: BODY_LEFT, type: WidthType.DXA },
            verticalAlign: VerticalAlign.TOP,
            borders: noBorders(),
            margins: { top: 160, right: 180, bottom: 0, left: 0 },
            children: [
              experienceHeader,
              ...resume.experience.flatMap((job) => buildExperienceItem(job)),
              ...(educationEntries.length
                ? [educationHeader, ...educationEntries.flatMap((entry) => buildEducationItem(entry))]
                : []),
              ...(aiInnovation.length
                ? [
                    aiInnovationHeader,
                    ...aiInnovation.flatMap((item) => [experienceBulletParagraph(item), blank(26)]),
                  ]
                : []),
            ],
          }),
          new TableCell({
            width: { size: BODY_RIGHT, type: WidthType.DXA },
            verticalAlign: VerticalAlign.TOP,
            borders: noBorders(),
            margins: { top: 160, right: 0, bottom: 0, left: 30 },
            children: [
              skillsHeader,
              ...skillCategories.flatMap((category) => [buildSkillCategoryBlock(category), blank(14)]),
              ...(awards.length
                ? [
                    blank(18, true),
                    awardsHeader,
                    ...awards.map((item, index) =>
                      buildSidebarListItem(item, { keepNext: index < awards.length - 1 }),
                    ),
                  ]
                : []),
              ...(volunteerExperience.length
                ? [
                    blank(18),
                    volunteerHeader,
                    ...volunteerExperience.map((item) => buildSidebarTextItem(item)),
                  ]
                : []),
            ],
          }),
        ],
      }),
    ],
  });
}

async function buildDocument() {
  const circularPhoto = await createCircularPhoto();

  return new Document({
    styles: {
      default: {
        document: {
          run: {
            font: "Arial",
            size: 18,
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: PAGE_WIDTH, height: PAGE_HEIGHT },
            margin: {
              top: PAGE_MARGIN,
              right: PAGE_MARGIN,
              bottom: PAGE_MARGIN,
              left: PAGE_MARGIN,
            },
          },
        },
        children: [
          buildFloatingPhoto(circularPhoto),
          await buildTitleBlock(),
          blank(6),
          buildSummaryBlock(),
          await buildContactBar(),
          await buildBodySection(),
        ],
      },
    ],
  });
}

async function buildResumeDoc() {
  resume = readResumeData();
  const outputInfo = createTemplateOutputInfo("professional-template", "Professional Template", resume.name);
  ensureDir(outputInfo.outputDir);
  const doc = await buildDocument();
  const buffer = await Packer.toBuffer(doc);

  fs.writeFileSync(outputInfo.outputPath, buffer);
  console.log(`Done: ${path.basename(outputInfo.outputPath)}`);
  return outputInfo;
}

function getOutputInfo(resumeName) {
  return createTemplateOutputInfo("professional-template", "Professional Template", resumeName);
}

if (require.main === module) {
  buildResumeDoc().catch((error) => {
    console.error(error);
    process.exit(1);
  });
}

module.exports = {
  buildResumeDoc,
  getOutputInfo,
};
