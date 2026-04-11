const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  LevelFormat,
  BorderStyle,
  TabStopType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  VerticalAlign,
  ImageRun,
} = require("docx");
const fs = require("fs");
const path = require("path");
const {
  readResumeData,
  ensureDir,
  createTemplateOutputInfo,
  getContactValue,
  normalizeEducationEntries,
  createAvatarPlaceholder,
} = require("../shared");

const ACCENT = "1F3A6E";
const GRAY = "555555";
const LIGHT_GRAY = "888888";
const CONTENT_WIDTH = 9360;
const PHOTO_W = 96;
const PHOTO_H = 96;

function sectionHeader(text) {
  return new Paragraph({
    spacing: { before: 160, after: 40 },
    border: {
      bottom: {
        style: BorderStyle.SINGLE,
        size: 8,
        color: ACCENT,
        space: 3,
      },
    },
    children: [
      new TextRun({
        text: text.toUpperCase(),
        bold: true,
        size: 22,
        color: ACCENT,
        font: "Arial",
      }),
    ],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 26, after: 26 },
    children: [
      new TextRun({
        text,
        size: 19,
        font: "Arial",
        color: "222222",
      }),
    ],
  });
}

function jobHeader(title, company, dateRange) {
  return new Paragraph({
    spacing: { before: 120, after: 26 },
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH }],
    children: [
      new TextRun({ text: title, bold: true, size: 21, font: "Arial", color: "111111" }),
      ...(company
        ? [
            new TextRun({ text: "  -  ", size: 19, font: "Arial", color: LIGHT_GRAY }),
            new TextRun({ text: company, size: 20, font: "Arial", color: ACCENT, bold: true }),
          ]
        : []),
      ...(dateRange
        ? [
            new TextRun({ text: "\t", size: 19 }),
            new TextRun({
              text: dateRange,
              size: 18,
              font: "Arial",
              color: LIGHT_GRAY,
              italics: true,
            }),
          ]
        : []),
    ],
  });
}

function subLabel(text) {
  return new Paragraph({
    spacing: { before: 20, after: 26 },
    children: [new TextRun({ text, size: 18, font: "Arial", color: GRAY, italics: true })],
  });
}

function skillRow(label, value) {
  return new Paragraph({
    spacing: { before: 22, after: 22 },
    children: [
      new TextRun({ text: `${label}  `, bold: true, size: 19, font: "Arial", color: "111111" }),
      new TextRun({ text: value, size: 19, font: "Arial", color: "333333" }),
    ],
  });
}

function spacer(points = 40) {
  return new Paragraph({
    spacing: { before: 0, after: points },
    children: [new TextRun("")],
  });
}

function buildHeader(resume, photoData) {
  const contactLineOne = [getContactValue(resume, "MAIL"), getContactValue(resume, "CALL"), getContactValue(resume, "LOCATION")]
    .filter(Boolean)
    .join("  •  ");
  const contactLineTwo = [getContactValue(resume, "LINK"), getContactValue(resume, "GIT")]
    .filter(Boolean)
    .join("  •  ");

  const photoCellChildren = photoData
    ? [
        new Paragraph({
          alignment: AlignmentType.LEFT,
          children: [
            new ImageRun({
              type: "jpg",
              data: photoData,
              transformation: { width: PHOTO_W, height: PHOTO_H },
              altText: {
                title: resume.name,
                description: "Profile avatar placeholder",
                name: "avatar",
              },
            }),
          ],
        }),
      ]
    : [new Paragraph({})];

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [photoData ? 1440 : 0, photoData ? 7920 : CONTENT_WIDTH],
    borders: {
      top: { style: BorderStyle.NONE, size: 0 },
      bottom: { style: BorderStyle.NONE, size: 0 },
      left: { style: BorderStyle.NONE, size: 0 },
      right: { style: BorderStyle.NONE, size: 0 },
      insideH: { style: BorderStyle.NONE, size: 0 },
      insideV: { style: BorderStyle.NONE, size: 0 },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: photoData ? 1440 : 0, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 0, bottom: 0, left: 0, right: 120 },
            children: photoCellChildren,
          }),
          new TableCell({
            width: { size: photoData ? 7920 : CONTENT_WIDTH, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 0, bottom: 0, left: 120, right: 0 },
            children: [
              new Paragraph({
                spacing: { before: 0, after: 40 },
                children: [
                  new TextRun({
                    text: (resume.name || "").toUpperCase(),
                    bold: true,
                    size: 52,
                    font: "Arial",
                    color: "0D1B3E",
                  }),
                ],
              }),
              new Paragraph({
                spacing: { before: 0, after: 60 },
                children: [
                  new TextRun({
                    text: resume.role || "",
                    size: 24,
                    font: "Arial",
                    color: ACCENT,
                    bold: true,
                  }),
                ],
              }),
              ...(contactLineOne
                ? [
                    new Paragraph({
                      spacing: { before: 0, after: 0 },
                      children: [
                        new TextRun({
                          text: contactLineOne,
                          size: 18,
                          font: "Arial",
                          color: GRAY,
                        }),
                      ],
                    }),
                  ]
                : []),
              ...(contactLineTwo
                ? [
                    new Paragraph({
                      spacing: { before: 20, after: 0 },
                      children: [
                        new TextRun({
                          text: contactLineTwo,
                          size: 18,
                          font: "Arial",
                          color: ACCENT,
                        }),
                      ],
                    }),
                  ]
                : []),
            ],
          }),
        ],
      }),
    ],
  });
}

function buildClassicDocument(resume, photoData) {
  const skillCategories = resume.skillCategories || [];
  const educationEntries = normalizeEducationEntries(resume.education);
  const awards = resume.certificationsAwards || [];
  const aiInnovation = resume.aiInnovation || [];
  const volunteerExperience = resume.volunteerExperience || [];

  const skillSectionContent = skillCategories.length
    ? skillCategories.map((item) => skillRow(`${item.label}:`, item.value))
    : (resume.skillRows || []).map((row, index) => skillRow(`Skills ${index + 1}:`, row.join(", ")));

  const experienceContent = (resume.experience || []).flatMap((job) => {
    const dateRange = [job.dates, job.location].filter(Boolean).join(" • ");
    return [
      jobHeader(job.title || "", job.company || "", dateRange),
      ...(job.project ? [subLabel(job.project)] : []),
      ...(job.bullets || []).map((item) => bullet(item)),
    ];
  });

  const educationContent = educationEntries.flatMap((entry) => [
    jobHeader(entry.degree || "", entry.institution || "", entry.dates || ""),
    ...(entry.location ? [subLabel(entry.location)] : []),
  ]);

  return new Document({
    numbering: {
      config: [
        {
          reference: "bullets",
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: "–",
              alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 440, hanging: 220 } } },
            },
          ],
        },
      ],
    },
    styles: {
      default: {
        document: {
          run: {
            font: "Arial",
            size: 20,
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: 12240, height: 15840 },
            margin: { top: 900, right: 1080, bottom: 900, left: 1080 },
          },
        },
        children: [
          buildHeader(resume, photoData),
          spacer(60),
          sectionHeader("Professional Summary"),
          spacer(20),
          new Paragraph({
            spacing: { before: 30, after: 50 },
            children: [
              new TextRun({
                text: resume.summary || "",
                size: 19,
                font: "Arial",
                color: "333333",
              }),
            ],
          }),
          ...(skillSectionContent.length
            ? [sectionHeader("Core Technical Skills"), spacer(30), ...skillSectionContent, spacer(20)]
            : []),
          ...(experienceContent.length
            ? [sectionHeader("Professional Experience"), ...experienceContent, spacer(30)]
            : []),
          ...(educationContent.length
            ? [sectionHeader("Education"), spacer(20), ...educationContent, spacer(20)]
            : []),
          ...(aiInnovation.length
            ? [
                sectionHeader("AI & Innovation"),
                spacer(20),
                ...aiInnovation.map((item) => bullet(item)),
                spacer(20),
              ]
            : []),
          ...(awards.length
            ? [
                sectionHeader("Certifications & Awards"),
                spacer(20),
                ...awards.map((item) =>
                  bullet([item.title, item.details].filter(Boolean).join(" — ")),
                ),
                spacer(20),
              ]
            : []),
          ...(volunteerExperience.length
            ? [
                sectionHeader("Volunteer Experience"),
                spacer(20),
                ...volunteerExperience.map((item) => bullet(item)),
                spacer(20),
              ]
            : []),
        ],
      },
    ],
  });
}

async function buildResumeDoc() {
  const resume = readResumeData();
  const outputInfo = createTemplateOutputInfo("classic", "Classic", resume.name);
  ensureDir(outputInfo.outputDir);

  const photoData = await createAvatarPlaceholder({
    size: 120,
    backgroundColor: "EEF4FA",
    accentColor: ACCENT,
    borderColor: ACCENT,
    borderWidth: 6,
  });
  const doc = buildClassicDocument(resume, photoData);
  const buffer = await Packer.toBuffer(doc);

  fs.writeFileSync(outputInfo.outputPath, buffer);
  console.log(`Done: ${path.basename(outputInfo.outputPath)}`);
  return outputInfo;
}

function getOutputInfo(resumeName) {
  return createTemplateOutputInfo("classic", "Classic", resumeName);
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
