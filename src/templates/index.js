const path = require("path");

const builderRegistry = {
  "professional-template": {
    key: "professional-template",
    label: "Professional Template",
    description: "Two-column modern template with strong visual hierarchy.",
    scriptPath: path.join(__dirname, "professional-template", "build.js"),
  },
  classic: {
    key: "classic",
    label: "Classic",
    description: "Single-column traditional resume layout for broad compatibility.",
    scriptPath: path.join(__dirname, "classic", "build.js"),
  },
};

function listBuilders() {
  return Object.values(builderRegistry).map(({ key, label, description, scriptPath }) => ({
    key,
    label,
    description,
    scriptPath,
  }));
}

function getBuilder(builderKey = "professional-template") {
  const builder = builderRegistry[builderKey];

  if (!builder) {
    throw new Error(`Unknown resume template: ${builderKey}`);
  }

  return builder;
}

module.exports = {
  listBuilders,
  getBuilder,
};
