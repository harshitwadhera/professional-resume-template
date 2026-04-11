const http = require("http");
const fs = require("fs");
const fsp = require("fs/promises");
const path = require("path");
const { listBuilders, getBuilder } = require("./templates");
const { defaultResumePath, readResumeData } = require("./templates/shared");

const rootDir = path.resolve(__dirname, "..");
const reviewUiDistDir = path.join(__dirname, "dist");
const templatesDir = path.join(__dirname, "templates");
const iconsModulePath = path.join(__dirname, "lib", "icons.js");
const resumePath = defaultResumePath;
const docxPreviewPath = path.join(
  rootDir,
  "node_modules",
  "docx-preview",
  "dist",
  "docx-preview.js",
);
const jsZipPath = path.join(rootDir, "node_modules", "jszip", "dist", "jszip.min.js");
const port = 4173;
const maxBodySize = 1024 * 1024 * 2;

function getDurationMs(startTime) {
  return Number(process.hrtime.bigint() - startTime) / 1_000_000;
}

function sendFile(res, filePath, contentType) {
  try {
    const content = fs.readFileSync(filePath);
    res.writeHead(200, { "Content-Type": contentType });
    res.end(content);
  } catch (error) {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end(`Not found: ${filePath}`);
  }
}

function sendJson(res, payload) {
  res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
  res.end(JSON.stringify(payload));
}

function sendStaticFile(res, relativePath, contentType) {
  return sendFile(res, path.join(reviewUiDistDir, relativePath), contentType);
}

function sendError(res, statusCode, message) {
  res.writeHead(statusCode, { "Content-Type": "application/json; charset=utf-8" });
  res.end(JSON.stringify({ error: message }));
}

function readResume() {
  return readResumeData(resumePath);
}

function resolveTemplate(builderKey) {
  return getBuilder(builderKey);
}

function readBuilderModule(builderKey) {
  const builder = resolveTemplate(builderKey);
  const modulePath = require.resolve(builder.scriptPath);

  for (const cachedModulePath of Object.keys(require.cache)) {
    if (cachedModulePath.startsWith(templatesDir) || cachedModulePath === iconsModulePath) {
      delete require.cache[cachedModulePath];
    }
  }

  return {
    builder,
    module: require(modulePath),
  };
}

function getOutputInfo(builderKey = "professional-template") {
  const resume = readResume();
  const { builder, module } = readBuilderModule(builderKey);
  const { outputFileName, outputPath } = module.getOutputInfo(resume.name);
  const outputExists = fs.existsSync(outputPath);

  return {
    builder,
    resume,
    outputFileName,
    outputPath,
    outputExists,
    outputModifiedAt: outputExists ? fs.statSync(outputPath).mtime.toISOString() : null,
    outputSize: outputExists ? fs.statSync(outputPath).size : null,
  };
}

function readRequestJson(req) {
  return new Promise((resolve, reject) => {
    let body = "";

    req.on("data", (chunk) => {
      body += chunk;

      if (body.length > maxBodySize) {
        reject(new Error("Request body is too large."));
        req.destroy();
      }
    });

    req.on("end", () => {
      if (!body.trim()) {
        resolve({});
        return;
      }

      try {
        resolve(JSON.parse(body));
      } catch (error) {
        reject(new Error("Invalid JSON body."));
      }
    });

    req.on("error", (error) => {
      reject(error);
    });
  });
}

function saveResume(data) {
  return fsp.writeFile(resumePath, `${JSON.stringify(data, null, 2)}\n`, "utf8");
}

function runBuild(builderKey = "professional-template") {
  const { builder, module } = readBuilderModule(builderKey);
  return Promise.resolve()
    .then(() => module.buildResumeDoc())
    .then(() => ({
      builderKey: builder.key,
      builderLabel: builder.label,
      stdout: `${builder.label} resume built successfully.`,
      stderr: "",
    }));
}

const server = http.createServer((req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (url.pathname === "/") {
      return sendStaticFile(res, "index.html", "text/html; charset=utf-8");
    }

    if (url.pathname === "/styles.css") {
      return sendStaticFile(res, "styles.css", "text/css; charset=utf-8");
    }

    if (url.pathname === "/app.js") {
      return sendStaticFile(res, "app.js", "application/javascript; charset=utf-8");
    }

    if (url.pathname === "/vendor/docx-preview.js") {
      return sendFile(res, docxPreviewPath, "application/javascript; charset=utf-8");
    }

    if (url.pathname === "/vendor/jszip.min.js") {
      return sendFile(res, jsZipPath, "application/javascript; charset=utf-8");
    }

    if (url.pathname === "/api/templates") {
      return sendJson(res, {
        templates: listBuilders().map((item) => ({
          key: item.key,
          label: item.label,
          description: item.description,
        })),
      });
    }

    if (url.pathname === "/api/script") {
      const builderKey = url.searchParams.get("template") || "professional-template";
      const builder = resolveTemplate(builderKey);
      return sendJson(res, {
        path: path.relative(rootDir, builder.scriptPath),
        template: {
          key: builder.key,
          label: builder.label,
        },
      });
    }

    if (url.pathname === "/api/resume" && req.method === "GET") {
      return sendJson(res, {
        path: path.relative(rootDir, resumePath),
        resume: readResume(),
      });
    }

    if (url.pathname === "/api/resume" && req.method === "POST") {
      const requestStart = process.hrtime.bigint();

      readRequestJson(req)
        .then((payload) => {
          const resume = payload?.resume;

          if (!resume || typeof resume !== "object" || Array.isArray(resume)) {
            sendError(res, 400, "Resume payload must be a JSON object.");
            return null;
          }

          const writeStart = process.hrtime.bigint();

          return saveResume(resume).then(() => {
            const writeMs = getDurationMs(writeStart);
            const totalMs = getDurationMs(requestStart);

            console.log(
              `[save] ${path.relative(rootDir, resumePath)} | write ${writeMs.toFixed(2)} ms | total ${totalMs.toFixed(2)} ms`,
            );

            sendJson(res, {
              ok: true,
              path: path.relative(rootDir, resumePath),
              timing: {
                totalMs,
                writeMs,
              },
            });
          });
        })
        .catch((error) => {
          sendError(res, 400, error.message);
        });
      return;
    }

    if (url.pathname === "/api/meta") {
      const builderKey = url.searchParams.get("template") || "professional-template";
      const outputInfo = getOutputInfo(builderKey);
      return sendJson(res, {
        template: {
          key: outputInfo.builder.key,
          label: outputInfo.builder.label,
        },
        scriptPath: path.relative(rootDir, outputInfo.builder.scriptPath),
        resumePath: path.relative(rootDir, resumePath),
        outputPath: path.relative(rootDir, outputInfo.outputPath),
        outputFileName: outputInfo.outputFileName,
        outputExists: outputInfo.outputExists,
        outputModifiedAt: outputInfo.outputModifiedAt,
        outputSize: outputInfo.outputSize,
      });
    }

    if (url.pathname === "/api/build" && req.method === "POST") {
      readRequestJson(req)
        .then((payload) => runBuild(payload?.template || "professional-template"))
        .then((result) => {
          const outputInfo = getOutputInfo(result.builderKey);

          sendJson(res, {
            ok: true,
            build: result,
            template: {
              key: outputInfo.builder.key,
              label: outputInfo.builder.label,
            },
            outputPath: path.relative(rootDir, outputInfo.outputPath),
            outputFileName: outputInfo.outputFileName,
          });
        })
        .catch((error) => {
          sendError(res, 500, error.message);
        });
      return;
    }

    if (url.pathname === "/api/docx") {
      const builderKey = url.searchParams.get("template") || "professional-template";
      const outputInfo = getOutputInfo(builderKey);

      if (!outputInfo.outputExists) {
        res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
        res.end("DOCX output not found.");
        return;
      }

      return sendFile(
        res,
        outputInfo.outputPath,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      );
    }

    if (url.pathname === "/download/docx") {
      const builderKey = url.searchParams.get("template") || "professional-template";
      const outputInfo = getOutputInfo(builderKey);

      if (!outputInfo.outputExists) {
        res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
        res.end("DOCX output not found.");
        return;
      }

      res.writeHead(200, {
        "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Disposition": `attachment; filename="${outputInfo.outputFileName}"`,
      });
      res.end(fs.readFileSync(outputInfo.outputPath));
      return;
    }

    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Not found");
  } catch (error) {
    sendError(res, 400, error.message);
  }
});

server.listen(port, () => {
  console.log(`Review page running at http://localhost:${port}`);
});
