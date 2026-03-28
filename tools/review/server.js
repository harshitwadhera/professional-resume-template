const http = require("http");
const fs = require("fs");
const path = require("path");

const rootDir = path.resolve(__dirname, "..", "..");
const reviewDir = __dirname;
const scriptPath = path.join(rootDir, "src", "builders", "novoresume", "build.js");
const resumePath = path.join(rootDir, "data", "harshit-wadhera-resume.json");
const resume = JSON.parse(fs.readFileSync(resumePath, "utf8"));
const outputFileName = `${resume.name} Resume.docx`;
const outputPath = path.join(rootDir, "output", "test file", outputFileName);
const docxPreviewPath = path.join(
  rootDir,
  "node_modules",
  "docx-preview",
  "dist",
  "docx-preview.js",
);
const jsZipPath = path.join(rootDir, "node_modules", "jszip", "dist", "jszip.min.js");
const port = 4173;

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

const server = http.createServer((req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);

  if (url.pathname === "/") {
    return sendFile(res, path.join(reviewDir, "index.html"), "text/html; charset=utf-8");
  }

  if (url.pathname === "/styles.css") {
    return sendFile(res, path.join(reviewDir, "styles.css"), "text/css; charset=utf-8");
  }

  if (url.pathname === "/app.js") {
    return sendFile(res, path.join(reviewDir, "app.js"), "application/javascript; charset=utf-8");
  }

  if (url.pathname === "/vendor/docx-preview.js") {
    return sendFile(res, docxPreviewPath, "application/javascript; charset=utf-8");
  }

  if (url.pathname === "/vendor/jszip.min.js") {
    return sendFile(res, jsZipPath, "application/javascript; charset=utf-8");
  }

  if (url.pathname === "/api/script") {
    return sendJson(res, {
      path: path.relative(rootDir, scriptPath),
      content: fs.readFileSync(scriptPath, "utf8"),
    });
  }

  if (url.pathname === "/api/meta") {
    const outputExists = fs.existsSync(outputPath);
    return sendJson(res, {
      scriptPath: path.relative(rootDir, scriptPath),
      outputPath: path.relative(rootDir, outputPath),
      outputFileName,
      outputExists,
      outputModifiedAt: outputExists ? fs.statSync(outputPath).mtime.toISOString() : null,
      outputSize: outputExists ? fs.statSync(outputPath).size : null,
    });
  }

  if (url.pathname === "/api/docx") {
    if (!fs.existsSync(outputPath)) {
      res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      res.end("DOCX output not found.");
      return;
    }

    return sendFile(
      res,
      outputPath,
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    );
  }

  if (url.pathname === "/download/docx") {
    if (!fs.existsSync(outputPath)) {
      res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      res.end("DOCX output not found.");
      return;
    }

    res.writeHead(200, {
      "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "Content-Disposition": `attachment; filename="${outputFileName}"`,
    });
    res.end(fs.readFileSync(outputPath));
    return;
  }

  res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
  res.end("Not found");
});

server.listen(port, () => {
  console.log(`Review page running at http://localhost:${port}`);
});
