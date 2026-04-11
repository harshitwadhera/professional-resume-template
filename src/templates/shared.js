const fs = require("fs");
const path = require("path");
const sharp = require("sharp");

const projectRoot = path.resolve(__dirname, "..", "..");
const defaultResumePath = path.join(projectRoot, "data", "candidate-resume.json");

function sanitizeFileName(value) {
  return String(value || "Candidate")
    .replace(/[<>:"/\\|?*]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function readResumeData(resumeFilePath = defaultResumePath) {
  return JSON.parse(fs.readFileSync(resumeFilePath, "utf8"));
}

function ensureDir(directoryPath) {
  fs.mkdirSync(directoryPath, { recursive: true });
}

function createTemplateOutputInfo(templateKey, templateLabel, resumeName) {
  const outputDir = path.join(projectRoot, "output", templateKey);
  const safeName = sanitizeFileName(resumeName);
  const outputFileName = `${safeName} Resume (${templateLabel}).docx`;

  return {
    outputDir,
    outputFileName,
    outputPath: path.join(outputDir, outputFileName),
  };
}

function getContactValue(resume, tag) {
  return resume?.contact?.find((item) => item.tag === tag)?.value || "";
}

function normalizeEducationEntries(education) {
  if (!education) {
    return [];
  }

  if (Array.isArray(education)) {
    return education.map((entry) => ({
      degree: entry.degree || entry.study || "",
      institution: entry.institution || entry.collegeSchool || "",
      dates: entry.dates || entry.years || "",
      location: entry.location || "",
    }));
  }

  if (typeof education === "object") {
    return [
      {
        degree: education.degree || education.study || "",
        institution: education.institution || education.collegeSchool || "",
        dates: education.dates || education.years || "",
        location: education.location || "",
      },
    ];
  }

  if (typeof education !== "string") {
    return [];
  }

  return [{ degree: education }];
}

async function createAvatarPlaceholder(options = {}) {
  const {
    size = 160,
    backgroundColor = "E8F2F0",
    accentColor = "4D9AA2",
    borderColor = accentColor,
    borderWidth = Math.max(6, Math.round(size * 0.05)),
  } = options;

  const innerRadius = size / 2 - borderWidth;
  const headRadius = size * 0.16;
  const headCenterY = size * 0.36;
  const torsoWidth = size * 0.52;
  const torsoHeight = size * 0.28;
  const torsoX = (size - torsoWidth) / 2;
  const torsoY = size * 0.52;

  const svg = Buffer.from(
    `<svg width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" xmlns="http://www.w3.org/2000/svg">
      <circle cx="${size / 2}" cy="${size / 2}" r="${size / 2 - borderWidth / 2}" fill="#${backgroundColor}" stroke="#${borderColor}" stroke-width="${borderWidth}" />
      <circle cx="${size / 2}" cy="${headCenterY}" r="${headRadius}" fill="#${accentColor}" />
      <path d="M ${torsoX} ${torsoY + torsoHeight}
               Q ${size / 2} ${torsoY - size * 0.04} ${torsoX + torsoWidth} ${torsoY + torsoHeight}
               Z"
            fill="#${accentColor}" />
    </svg>`,
  );

  return sharp(svg).png().toBuffer();
}

module.exports = {
  projectRoot,
  defaultResumePath,
  readResumeData,
  ensureDir,
  createTemplateOutputInfo,
  getContactValue,
  normalizeEducationEntries,
  createAvatarPlaceholder,
};
