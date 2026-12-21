
pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

const pdfFile = document.getElementById("pdfFile");
const dropArea = document.getElementById("dropArea");
const fileCard = document.getElementById("fileCard");
const fileName = document.getElementById("fileName");
const fileSize = document.getElementById("fileSize");
const removeFile = document.getElementById("removeFile");
const convertButton = document.getElementById("convertButton");
const progressSection = document.getElementById("progressSection");
const progressStatus = document.getElementById("progressStatus");
const progressPercent = document.getElementById("progressPercent");
const progressBar = document.getElementById("progressBar");
const result = document.getElementById("result");
const resultInfo = document.getElementById("resultInfo");
const downloadButton = document.getElementById("downloadButton");

let selectedFile = null;
let convertedBlob = null;
let isProcessing = false;

const MAX_FILE_SIZE = 50 * 1024 * 1024;
const MAX_PAGES = 25;

function formatSize(bytes) {
  return bytes < 1024 * 1024
    ? (bytes / 1024).toFixed(1) + " KB"
    : (bytes / (1024 * 1024)).toFixed(2) + " MB";
}

function setProgress(percent, message) {
  progressBar.style.width = percent + "%";
  progressPercent.textContent = percent + "%";
  progressStatus.textContent = message;
}

function selectFile(file) {
  if (!file) return;

  if (
    file.type !== "application/pdf" &&
    !file.name.toLowerCase().endsWith(".pdf")
  ) {
    alert("Please select a valid PDF file.");
    return;
  }

  if (file.size > MAX_FILE_SIZE) {
    alert("Please choose a PDF smaller than 50 MB.");
    return;
  }

  selectedFile = file;
  convertedBlob = null;

  fileName.textContent = file.name;
  fileSize.textContent = formatSize(file.size);

  fileCard.classList.remove("hidden");
  result.classList.add("hidden");
  progressSection.classList.add("hidden");

  convertButton.disabled = false;
  convertButton.textContent = "Convert PDF to Word →";

  pdfFile.value = "";
}

pdfFile.addEventListener("change", function () {
  selectFile(this.files[0]);
});

dropArea.addEventListener("dragover", function (event) {
  event.preventDefault();
  dropArea.classList.add("dragover");
});

dropArea.addEventListener("dragleave", function () {
  dropArea.classList.remove("dragover");
});

dropArea.addEventListener("drop", function (event) {
  event.preventDefault();
  dropArea.classList.remove("dragover");
  selectFile(event.dataTransfer.files[0]);
});

removeFile.addEventListener("click", function () {
  if (isProcessing) return;

  selectedFile = null;
  convertedBlob = null;

  fileCard.classList.add("hidden");
  progressSection.classList.add("hidden");
  result.classList.add("hidden");

  convertButton.disabled = true;
  convertButton.textContent = "Convert PDF to Word →";
});

// Extract text while keeping approximate reading order.
async function extractPageText(page) {
  const content = await page.getTextContent();
  const lines = new Map();

  for (const item of content.items) {
    if (!item.str || !item.str.trim()) continue;

    const x = item.transform[4];
    const y = Math.round(item.transform[5] / 3) * 3;

    if (!lines.has(y)) {
      lines.set(y, []);
    }

    lines.get(y).push({
      x,
      text: item.str
    });
  }

  const sortedY = [...lines.keys()].sort((a, b) => b - a);

  return sortedY.map(y => {
    return lines.get(y)
      .sort((a, b) => a.x - b.x)
      .map(item => item.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
  }).filter(Boolean);
}

// Render each PDF page into a high-quality image.
async function renderPageImage(page) {
  const originalViewport = page.getViewport({ scale: 1 });

  const scale = Math.min(
    1.5,
    1800 / Math.max(
      originalViewport.width,
      originalViewport.height
    )
  );

  const viewport = page.getViewport({ scale });

  const canvas = document.createElement("canvas");
  const context = canvas.getContext("2d");

  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);

  await page.render({
    canvasContext: context,
    viewport: viewport
  }).promise;

  const dataURL = canvas.toDataURL("image/jpeg", 0.85);
  const base64 = dataURL.split(",")[1];

  const binary = atob(base64);
  const imageBytes = new Uint8Array(binary.length);

  for (let i = 0; i < binary.length; i++) {
    imageBytes[i] = binary.charCodeAt(i);
  }

  // Fit the original page inside a standard Word page.
  const maxWidth = 768;
  const maxHeight = 1008;

  const ratio = Math.min(
    maxWidth / canvas.width,
    maxHeight / canvas.height
  );

  const width = canvas.width * ratio;
  const height = canvas.height * ratio;

  canvas.width = 0;
  canvas.height = 0;

  return {
    bytes: imageBytes,
    width,
    height
  };
}

convertButton.addEventListener("click", async function () {
  if (!selectedFile || isProcessing) return;

  isProcessing = true;
  convertButton.disabled = true;

  result.classList.add("hidden");
  progressSection.classList.remove("hidden");

  let pdf = null;

  try {
    setProgress(3, "Opening your PDF...");

    const buffer = await selectedFile.arrayBuffer();

    pdf = await pdfjsLib.getDocument({
      data: new Uint8Array(buffer)
    }).promise;

    if (pdf.numPages > MAX_PAGES) {
      throw new Error(
        "This demo supports PDFs with up to " +
        MAX_PAGES +
        " pages. Please try a smaller document."
      );
    }

    const visualPages = [];
    const editablePages = [];

    let extractedLines = 0;

    // Process every page individually.
    for (
      let pageNumber = 1;
      pageNumber <= pdf.numPages;
      pageNumber++
    ) {
      const progress = Math.round(
        5 + ((pageNumber - 1) / pdf.numPages) * 75
      );

      setProgress(
        progress,
        "Processing page " +
        pageNumber +
        " of " +
        pdf.numPages
      );

      const page = await pdf.getPage(pageNumber);

      // Preserve the visual appearance of the page.
      const pageImage = await renderPageImage(page);

      visualPages.push({
        ...pageImage,
        pageNumber
      });

      // Extract text for editing.
      const lines = await extractPageText(page);

      editablePages.push({
        pageNumber,
        lines
      });

      extractedLines += lines.length;

      page.cleanup();
    }

    setProgress(84, "Building your Word document...");

    const visualChildren = [];

    // Original PDF pages as images.
    for (let i = 0; i < visualPages.length; i++) {
      const page = visualPages[i];

      visualChildren.push(
        new docx.Paragraph({
          alignment: docx.AlignmentType.CENTER,
          spacing: {
            before: 0,
            after: 0
          },
          pageBreakBefore: i > 0,
          children: [
            new docx.ImageRun({
              data: page.bytes,
              transformation: {
                width: page.width,
                height: page.height
              }
            })
          ]
        })
      );
    }

    // Start the editable text section on a new page.
    const textChildren = [
      new docx.Paragraph({
        text: "Editable Text Extracted from PDF",
        heading: docx.HeadingLevel.HEADING_1,
        pageBreakBefore: true
      }),

      new docx.Paragraph({
        text:
          "The following text was extracted from the original PDF. " +
          "It can be selected, copied and edited in Word."
      })
    ];

    for (const page of editablePages) {
      textChildren.push(
        new docx.Paragraph({
          text: "Page " + page.pageNumber,
          heading: docx.HeadingLevel.HEADING_2
        })
      );

      if (page.lines.length === 0) {
        textChildren.push(
          new docx.Paragraph({
            children: [
              new docx.TextRun({
                text: "[No extractable text found on this page.]",
                italics: true,
                color: "888888"
              })
            ]
          })
        );
      } else {
        for (const line of page.lines) {
          textChildren.push(
            new docx.Paragraph({
              children: [
                new docx.TextRun({
                  text: line,
                  size: 22
                })
              ],
              spacing: {
                after: 100
              }
            })
          );
        }
      }
    }

    setProgress(92, "Creating your DOCX file...");

    const document = new docx.Document({
      sections: [
        {
          properties: {
            page: {
              size: {
                width: 12240,
                height: 15840
              },
              margin: {
                top: 360,
                bottom: 360,
                left: 360,
                right: 360
              }
            }
          },
          children: [
            ...visualChildren,
            ...textChildren
          ]
        }
      ]
    });

    convertedBlob = await docx.Packer.toBlob(document);

    setProgress(100, "Your Word document is ready!");

    resultInfo.textContent =
      pdf.numPages +
      " original page(s) preserved as images. " +
      extractedLines +
      " editable text line(s) extracted.";

    result.classList.remove("hidden");

  } catch (error) {
    console.error(error);

    alert(
      "Conversion failed: " +
      (error.message || "Please try another PDF.")
    );

    progressSection.classList.add("hidden");

  } finally {
    if (pdf) {
      try {
        await pdf.destroy();
      } catch (e) {
        console.warn("PDF cleanup issue:", e);
      }
    }

    isProcessing = false;
    convertButton.disabled = !selectedFile;
  }
});

downloadButton.addEventListener("click", function () {
  if (!convertedBlob || !selectedFile) return;

  const originalName = selectedFile.name.replace(/\.pdf$/i, "");
  const url = URL.createObjectURL(convertedBlob);

  const link = document.createElement("a");
  link.href = url;
  link.download = originalName + ".docx";

  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 2000);
});
