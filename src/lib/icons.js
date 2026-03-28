const { ImageRun } = require("docx");
const feather = require("feather-icons");
const fs = require("fs");
const sharp = require("sharp");

function normalizeColor(color) {
  return color.startsWith("#") ? color : `#${color}`;
}

async function createIconRun(name, options = {}) {
  const {
    size = 16,
    color = "111111",
    strokeWidth = 2,
  } = options;

  const icon = feather.icons[name];

  if (!icon) {
    throw new Error(`Unknown feather icon: ${name}`);
  }

  const svg = icon.toSvg({
    width: size,
    height: size,
    stroke: normalizeColor(color),
    "stroke-width": strokeWidth,
  });

  const svgBuffer = Buffer.from(svg);
  const pngBuffer = await sharp(svgBuffer).png().toBuffer();

  return new ImageRun({
    type: "svg",
    data: svgBuffer,
    fallback: {
      type: "png",
      data: pngBuffer,
      transformation: { width: size, height: size },
    },
    transformation: { width: size, height: size },
    altText: {
      title: `${name} icon`,
      description: `${name} icon`,
      name: `${name}-icon`,
    },
  });
}

async function createIconRunFromFile(filePath, options = {}) {
  const { size = 16, title = "custom icon" } = options;
  const svgBuffer = fs.readFileSync(filePath);
  const pngBuffer = await sharp(svgBuffer).png().toBuffer();

  return new ImageRun({
    type: "svg",
    data: svgBuffer,
    fallback: {
      type: "png",
      data: pngBuffer,
      transformation: { width: size, height: size },
    },
    transformation: { width: size, height: size },
    altText: {
      title,
      description: title,
      name: title.replace(/\s+/g, "-").toLowerCase(),
    },
  });
}

module.exports = {
  createIconRun,
  createIconRunFromFile,
};
