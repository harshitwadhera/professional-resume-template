const refreshButton = document.getElementById("refresh-button");
const downloadButton = document.getElementById("download-button");
const scriptPath = document.getElementById("script-path");
const scriptViewer = document.getElementById("script-viewer");
const outputMeta = document.getElementById("output-meta");
const previewViewer = document.getElementById("preview-viewer");

async function loadScript() {
  const response = await fetch("/api/script");
  const data = await response.json();
  scriptPath.textContent = data.path;
  scriptViewer.textContent = data.content;
}

async function loadMeta() {
  const response = await fetch("/api/meta");
  const data = await response.json();

  if (!data.outputExists) {
    outputMeta.textContent = `${data.outputPath} is missing.`;
    downloadButton.textContent = "Download Resume";
    return;
  }

  outputMeta.textContent = `${data.outputPath} | ${data.outputSize} bytes | updated ${data.outputModifiedAt}`;
  downloadButton.textContent = `Download ${data.outputFileName}`;
}

async function loadPreview() {
  previewViewer.innerHTML = '<p class="placeholder">Rendering DOCX preview...</p>';

  const response = await fetch("/api/docx");

  if (!response.ok) {
    previewViewer.innerHTML = '<p class="placeholder">DOCX output not found yet.</p>';
    return;
  }

  const arrayBuffer = await response.arrayBuffer();
  previewViewer.innerHTML = "";
  await docx.renderAsync(arrayBuffer, previewViewer, null, {
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
  });
}

async function refreshAll() {
  refreshButton.disabled = true;

  try {
    await Promise.all([loadScript(), loadMeta()]);
    await loadPreview();
  } catch (error) {
    previewViewer.innerHTML = `<p class="placeholder">${error.message}</p>`;
  } finally {
    refreshButton.disabled = false;
  }
}

refreshButton.addEventListener("click", refreshAll);
refreshAll();
