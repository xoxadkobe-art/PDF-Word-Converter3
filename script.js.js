// Configure PDF.js worker
if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

// State
let currentMode = "pdf-to-word"; // 'pdf-to-word' | 'word-to-pdf'
let selectedFile = null;
let activeDownloadUrl = null;

// DOM Elements
const tabPdf = document.getElementById("tab-pdf");
const tabWord = document.getElementById("tab-word");
const modeTitle = document.getElementById("mode-title");
const modeDesc = document.getElementById("mode-desc");
const pdfOptions = document.getElementById("pdf-options");
const preserveVisualsCheckbox = document.getElementById("preserve-visuals");
const fileHint = document.getElementById("file-hint");

const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("file-input");
const fileCard = document.getElementById("file-card");
const fileBadge = document.getElementById("file-badge");
const fileNameEl = document.getElementById("file-name");
const fileSizeEl = document.getElementById("file-size");
const removeFileBtn = document.getElementById("remove-file");

const progressWrap = document.getElementById("progress-wrap");
const progressLabel = document.getElementById("progress-label");
const progressPercent = document.getElementById("progress-percent");
const progressBar = document.getElementById("progress-bar");

const errorBox = document.getElementById("error-box");
const errorText = document.getElementById("error-text");
const successBox = document.getElementById("success-box");
const successText = document.getElementById("success-text");

const convertBtn = document.getElementById("convert-btn");
const downloadBtn = document.getElementById("download-btn");
const resetBtn = document.getElementById("reset-btn");
const pdfSandbox = document.getElementById("pdf-render-sandbox");

// Helpers
function formatBytes(bytes) {
  if (bytes === 0) return "0 Bytes";
  const k = 1024;
  const sizes = ["Bytes", "KB", "MB", "GB"];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return `${parseFloat((bytes / Math.pow(k, i)).toFixed(2))} ${sizes[i]}`;
}

function revokeDownloadUrl() {
  if (activeDownloadUrl) {
    URL.revokeObjectURL(activeDownloadUrl);
    activeDownloadUrl = null;
  }
}

function updateProgress(percent, label) {
  const clamped = Math.max(0, Math.min(100, Math.round(percent)));
  progressWrap.classList.remove("hidden");
  progressBar.style.width = `${clamped}%`;
  progressPercent.textContent = `${clamped}%`;
  if (label) progressLabel.textContent = label;
}

function showError(message) {
  errorText.textContent = message;
  errorBox.classList.remove("hidden");
  successBox.classList.add("hidden");
}

function showSuccess(message) {
  successText.textContent = message;
  successBox.classList.remove("hidden");
  errorBox.classList.add("hidden");
}

function clearAlerts() {
  errorBox.classList.add("hidden");
  successBox.classList.add("hidden");
}

function resetUI() {
  revokeDownloadUrl();
  selectedFile = null;
  fileInput.value = "";
  fileCard.classList.add("hidden");
  progressWrap.classList.add("hidden");
  progressBar.style.width = "0%";
  clearAlerts();
  convertBtn.classList.remove("hidden");
  convertBtn.disabled = true;
  downloadBtn.classList.add("hidden");
  resetBtn.classList.add("hidden");
  pdfSandbox.innerHTML = "";
}

function switchMode(mode) {
  currentMode = mode;
  resetUI();

  if (mode === "pdf-to-word") {
    tabPdf.classList.add("active");
    tabPdf.setAttribute("aria-selected", "true");
    tabWord.classList.remove("active");
    tabWord.setAttribute("aria-selected", "false");

    modeTitle.textContent = "Convert PDF to Editable Word (.docx)";
    modeDesc.textContent =
      "Upload a PDF to extract text, headings, and structure into a real Microsoft Word document.";
    pdfOptions.classList.remove("hidden");
    fileInput.accept = ".pdf,application/pdf";
    fileHint.textContent = "Supports .pdf files";
    convertBtn.textContent = "Convert to Word";
  } else {
    tabWord.classList.add("active");
    tabWord.setAttribute("aria-selected", "true");
    tabPdf.classList.remove("active");
    tabPdf.setAttribute("aria-selected", "false");

    modeTitle.textContent = "Convert Word (.docx) to PDF";
    modeDesc.textContent =
      "Upload a Microsoft Word document to preserve text, tables, and images in a PDF file.";
    pdfOptions.classList.add("hidden");
    fileInput.accept =
      ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    fileHint.textContent = "Supports .docx files";
    convertBtn.textContent = "Convert to PDF";
  }
}

function handleFileSelect(file) {
  clearAlerts();
  revokeDownloadUrl();
  downloadBtn.classList.add("hidden");
  resetBtn.classList.add("hidden");
  convertBtn.classList.remove("hidden");
  progressWrap.classList.add("hidden");

  if (!file) return;

  const lowerName = file.name.toLowerCase();

  if (currentMode === "pdf-to-word") {
    if (!lowerName.endsWith(".pdf")) {
      showError("Please upload a valid .pdf file for PDF to Word conversion.");
      return;
    }
    fileBadge.textContent = "PDF";
    fileBadge.classList.remove("docx");
  } else {
    if (lowerName.endsWith(".doc")) {
      showError(
        "Legacy .doc files are not supported in the browser. Please save as .docx and try again."
      );
      return;
    }
    if (!lowerName.endsWith(".docx")) {
      showError("Please upload a valid .docx file for Word to PDF conversion.");
      return;
    }
    fileBadge.textContent = "DOCX";
    fileBadge.classList.add("docx");
  }

  selectedFile = file;
  fileNameEl.textContent = file.name;
  fileSizeEl.textContent = formatBytes(file.size);
  fileCard.classList.remove("hidden");
  convertBtn.disabled = false;
}

// ---------- CONVERSION 1: PDF -> DOCX ----------
async function convertPdfToWord(file) {
  if (!window.pdfjsLib || !window.docx) {
    throw new Error(
      "Required conversion libraries failed to load. Please check your internet connection and reload."
    );
  }

  const {
    Document,
    Packer,
    Paragraph,
    TextRun,
    HeadingLevel,
    ImageRun,
    PageBreak,
  } = window.docx;

  updateProgress(10, "Reading PDF file...");
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const totalPages = pdf.numPages;

  if (totalPages === 0) {
    throw new Error("The uploaded PDF contains no pages.");
  }

  const preserveVisuals = preserveVisualsCheckbox.checked;
  const sections = [];

  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    const progress = 15 + (pageNum / totalPages) * 70;
    updateProgress(
      progress,
      `Processing page ${pageNum} of ${totalPages}...`
    );

    const page = await pdf.getPage(pageNum);
    const children = [];

    if (preserveVisuals) {
      // Render page to high-res canvas and embed into Word document
      const viewport = page.getViewport({ scale: 1.8 });
      const canvas = document.createElement("canvas");
      const ctx = canvas.getContext("2d");
      canvas.width = viewport.width;
      canvas.height = viewport.height;

      await page.render({ canvasContext: ctx, viewport }).promise;

      const dataUrl = canvas.toDataURL("image/png");
      const base64Data = dataUrl.split(",")[1];
      const binaryString = atob(base64Data);
      const imageBytes = new Uint8Array(binaryString.length);
      for (let i = 0; i < binaryString.length; i++) {
        imageBytes[i] = binaryString.charCodeAt(i);
      }

      // Scale image to fit standard Word page width (~600px)
      const targetWidth = 595;
      const targetHeight = Math.round(
        (viewport.height / viewport.width) * targetWidth
      );

      children.push(
        new Paragraph({
          children: [
            new ImageRun({
              data: imageBytes,
              transformation: { width: targetWidth, height: targetHeight },
            }),
          ],
        })
      );
    } else {
      // Extract editable text grouped by visual lines
      const textContent = await page.getTextContent();
      const linesMap = new Map();

      for (const item of textContent.items) {
        if (!item.str || !item.str.trim()) continue;
        // Group items sharing roughly the same Y coordinate
        const yKey = Math.round(item.transform[5] / 4) * 4;
        const fontSize = Math.abs(item.transform[0]) || 12;
        if (!linesMap.has(yKey)) {
          linesMap.set(yKey, { y: yKey, fontSize, parts: [] });
        }
        const entry = linesMap.get(yKey);
        entry.fontSize = Math.max(entry.fontSize, fontSize);
        entry.parts.push({ x: item.transform[4], text: item.str });
      }

      // Sort top-to-bottom (higher Y first in PDF coordinates)
      const sortedLines = Array.from(linesMap.values()).sort(
        (a, b) => b.y - a.y
      );

      if (sortedLines.length === 0) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: `[No selectable text found on page ${pageNum}. Try enabling "Preserve exact visual layout" for scanned PDFs.]`,
                italics: true,
                color: "666666",
              }),
            ],
          })
        );
      } else {
        for (const line of sortedLines) {
          line.parts.sort((a, b) => a.x - b.x);
          const lineText = line.parts
            .map((p) => p.text)
            .join(" ")
            .replace(/\s+/g, " ")
            .trim();

          if (!lineText) continue;

          if (line.fontSize >= 18) {
            children.push(
              new Paragraph({
                text: lineText,
                heading: HeadingLevel.HEADING_1,
                spacing: { after: 140 },
              })
            );
          } else if (line.fontSize >= 14.5) {
            children.push(
              new Paragraph({
                text: lineText,
                heading: HeadingLevel.HEADING_2,
                spacing: { after: 120 },
              })
            );
          } else {
            children.push(
              new Paragraph({
                children: [new TextRun({ text: lineText, size: 22 })],
                spacing: { after: 100 },
              })
            );
          }
        }
      }
    }

    if (pageNum < totalPages && !preserveVisuals) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    }

    sections.push({ children });
  }

  updateProgress(92, "Building Word (.docx) file...");
  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  const outputName = file.name.replace(/\.pdf$/i, "") + ".docx";

  return { blob, outputName };
}

// ---------- CONVERSION 2: DOCX -> PDF ----------
async function convertWordToPdf(file) {
  if (!window.mammoth || !window.html2pdf) {
    throw new Error(
      "Required conversion libraries failed to load. Please check your internet connection and reload."
    );
  }

  updateProgress(15, "Reading Word document...");
  const arrayBuffer = await file.arrayBuffer();

  updateProgress(40, "Parsing text, tables, and images...");
  const result = await mammoth.convertToHtml({ arrayBuffer });

  if (!result.value || !result.value.trim()) {
    throw new Error(
      "Could not extract readable content from this Word document."
    );
  }

  pdfSandbox.innerHTML = result.value;

  updateProgress(70, "Rendering PDF pages...");
  const outputName = file.name.replace(/\.docx$/i, "") + ".pdf";

  const opt = {
    margin: 12,
    filename: outputName,
    image: { type: "jpeg", quality: 0.96 },
    html2canvas: { scale: 2, useCORS: true, logging: false },
    jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
  };

  const blob = await html2pdf()
    .set(opt)
    .from(pdfSandbox)
    .outputPdf("blob");

  pdfSandbox.innerHTML = "";
  return { blob, outputName };
}

// Event Listeners
tabPdf.addEventListener("click", () => switchMode("pdf-to-word"));
tabWord.addEventListener("click", () => switchMode("word-to-pdf"));

dropzone.addEventListener("click", () => fileInput.click());
dropzone.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    fileInput.click();
  }
});

fileInput.addEventListener("change", (e) => {
  if (e.target.files.length > 0) handleFileSelect(e.target.files[0]);
});

dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropzone.classList.add("dragover");
});

dropzone.addEventListener("dragleave", () => {
  dropzone.classList.remove("dragover");
});

dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  if (e.dataTransfer.files.length > 0) {
    handleFileSelect(e.dataTransfer.files[0]);
  }
});

removeFileBtn.addEventListener("click", resetUI);
resetBtn.addEventListener("click", resetUI);

convertBtn.addEventListener("click", async () => {
  if (!selectedFile) return;
  clearAlerts();
  revokeDownloadUrl();
  convertBtn.disabled = true;

  try {
    const result =
      currentMode === "pdf-to-word"
        ? await convertPdfToWord(selectedFile)
        : await convertWordToPdf(selectedFile);

    activeDownloadUrl = URL.createObjectURL(result.blob);
    downloadBtn.href = activeDownloadUrl;
    downloadBtn.download = result.outputName;
    downloadBtn.textContent = `Download ${result.outputName}`;

    updateProgress(100, "Done!");
    showSuccess(
      `Successfully converted "${selectedFile.name}" (${formatBytes(
        result.blob.size
      )}).`
    );

    convertBtn.classList.add("hidden");
    downloadBtn.classList.remove("hidden");
    resetBtn.classList.remove("hidden");
  } catch (err) {
    console.error(err);
    progressWrap.classList.add("hidden");
    convertBtn.disabled = false;
    showError(
      err && err.message
        ? `Conversion failed: ${err.message}`
        : "An unexpected error occurred during conversion. Please try a different file."
    );
  }
});

// Clean up temporary Blob URL on tab close
window.addEventListener("beforeunload", revokeDownloadUrl);