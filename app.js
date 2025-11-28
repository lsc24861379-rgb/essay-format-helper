(function () {
  const form = document.getElementById("format-form");
  const resultPanel = document.getElementById("result-panel");
  const fileNameEl = document.getElementById("file-name");
  const issuesList = document.getElementById("issues-list");
  const downloadSection = document.getElementById("download-section");
  const statusMessage = document.getElementById("status-message");
  const downloadBtn = document.getElementById("download-btn");

  const FILE_SIZE_LIMIT_MB = 5;

  let lastFormattedBlobUrl = null;
  let lastPlainText = "";
  let lastFormatMode = "none";
  let lastReferenceEntries = [];

  form.addEventListener("submit", (e) => {
    e.preventDefault();

    const fileInput = document.getElementById("file-input");
    const lineSpacing = document.getElementById("line-spacing").value;
    const margin = document.getElementById("margin").value;
    const alignment = document.getElementById("alignment").value;
    const formatMode = document.querySelector(
      'input[name="format-mode"]:checked'
    ).value;

    const file = fileInput.files[0];

    if (!file) {
      showStatus("Please upload a .docx file first.", "error");
      return;
    }

    if (!file.name.toLowerCase().endsWith(".docx")) {
      showStatus("Only .docx files are supported at the moment.", "error");
      return;
    }

    const sizeInMb = file.size / 1024 / 1024;
    if (sizeInMb > FILE_SIZE_LIMIT_MB) {
      showStatus(
        `This file is about ${sizeInMb.toFixed(
          1
        )} MB. For smoother processing, please keep it under ${FILE_SIZE_LIMIT_MB} MB.`,
        "warning"
      );
    } else {
      showStatus("Analyzing formatting…", "info");
    }

    resultPanel.classList.add("hidden");
    downloadSection.classList.add("hidden");
    issuesList.innerHTML = "";
    fileNameEl.textContent = "";

    analyzeFormattingWithMammoth(file, {
      lineSpacing,
      margin,
      alignment,
      formatMode,
    })
      .then((analysisResult) => {
        lastPlainText = analysisResult.plainText;
        lastFormatMode = analysisResult.formatMode;
        lastReferenceEntries = analysisResult.referenceEntries || [];
        renderResult(file, analysisResult);
        renderReferenceEditor(lastReferenceEntries);
        showStatus("Analysis complete.", "success");
      })
      .catch((err) => {
        console.error(err);
        showStatus(
          "Something went wrong while analyzing the file. Please try again.",
          "error"
        );
      });
  });

  function showStatus(text, type) {
    statusMessage.textContent = text || "";
    statusMessage.className = "status-message";

    if (!text) return;

    if (type === "error") {
      statusMessage.style.color = "#d12c36";
    } else if (type === "warning") {
      statusMessage.style.color = "#b88a00";
    } else if (type === "success") {
      statusMessage.style.color = "#138b3b";
    } else {
      statusMessage.style.color = "#555";
    }
  }

  function analyzeFormattingWithMammoth(file, options) {
    const { lineSpacing, margin, alignment, formatMode } = options;

    return new Promise((resolve, reject) => {
      const reader = new FileReader();

      reader.onerror = () => reject(reader.error);

      reader.onload = async () => {
        try {
          const arrayBuffer = reader.result;

          const { value: html } = await mammoth.convertToHtml({ arrayBuffer });

          const container = document.createElement("div");
          container.innerHTML = html;

          const textContent = container.textContent || "";
          const words = textContent
            .trim()
            .split(/\s+/)
            .filter(Boolean);
          const wordCount = words.length;

          const paragraphs = container.querySelectorAll("p");
          const paragraphCount = paragraphs.length;

          let hasReferenceSection = false;
          const referenceKeywords = ["references", "reference", "works cited"];

          container
            .querySelectorAll("p, h1, h2, h3, h4, h5")
            .forEach((el) => {
              const t = (el.textContent || "").trim().toLowerCase();
              if (!t) return;
              referenceKeywords.forEach((kw) => {
                if (t === kw || t === kw + ":" || t === kw + ".") {
                  hasReferenceSection = true;
                }
              });
            });

          const issues = [];

          issues.push({
            type: "ok",
            text: `Estimated word count: ~${wordCount} words.`,
          });

          issues.push({
            type: "ok",
            text: `Estimated paragraph count: ${paragraphCount} paragraphs.`,
          });

          if (hasReferenceSection) {
            issues.push({
              type: "ok",
              text:
                "A section that looks like a References / Works Cited section was detected.",
            });
          } else {
            issues.push({
              type: "error",
              text:
                "No clear References / Works Cited section detected. For APA/MLA essays, this is usually required.",
            });
          }

          issues.push({
            type: "ok",
            text: `Required line spacing: ${normalizeLineSpacing(
              lineSpacing
            )}.`,
          });

          issues.push({
            type: "ok",
            text: `Required margins: ${margin} inch on all sides.`,
          });

          issues.push({
            type: "ok",
            text: `Required main alignment: ${alignment}.`,
          });

          issues.push({
            type: "ok",
            text:
              "Required font: Times New Roman, 12pt (fixed requirement in this tool).",
          });

          if (formatMode === "apa") {
            issues.push({
              type: "ok",
              text:
                "APA 7th one-click formatting mode selected. Layout (font, spacing, margins, indentation, references block) will follow basic APA rules.",
            });
          } else if (formatMode === "mla") {
            issues.push({
              type: "ok",
              text:
                "MLA 9th one-click formatting mode selected. Layout will follow basic MLA rules.",
            });
          } else {
            issues.push({
              type: "ok",
              text:
                "No automatic formatting selected. The tool only checks your chosen requirements.",
            });
          }

          const referenceEntries = extractReferenceEntries(
            textContent,
            formatMode
          );

          const canDownload = formatMode === "apa" || formatMode === "mla";

          resolve({
            issues,
            canDownload,
            formatMode,
            plainText: textContent,
            referenceEntries,
          });
        } catch (err) {
          reject(err);
        }
      };

      reader.readAsArrayBuffer(file);
    });
  }

  function renderResult(file, analysisResult) {
    const { issues, canDownload, formatMode } = analysisResult;

    resultPanel.classList.remove("hidden");
    fileNameEl.textContent = `File: ${file.name}`;
    issuesList.innerHTML = "";

    issues.forEach((issue) => {
      const li = document.createElement("li");
      li.textContent = issue.text;
      li.classList.add(issue.type === "error" ? "error" : "ok");
      issuesList.appendChild(li);
    });

    if (lastFormattedBlobUrl) {
      URL.revokeObjectURL(lastFormattedBlobUrl);
      lastFormattedBlobUrl = null;
    }

    if (canDownload) {
      downloadSection.classList.remove("hidden");
      downloadBtn.onclick = async (e) => {
        e.preventDefault();
        try {
          showStatus("Preparing formatted .docx…", "info");

          if (!window.docx) {
            throw new Error("docx library is not loaded.");
          }

          const blob = await generateFormattedDocx(
            lastPlainText,
            lastFormatMode,
            lastReferenceEntries
          );
          if (lastFormattedBlobUrl) {
            URL.revokeObjectURL(lastFormattedBlobUrl);
          }
          lastFormattedBlobUrl = URL.createObjectURL(blob);

          const a = document.createElement("a");
          a.href = lastFormattedBlobUrl;
          const suffix =
            lastFormatMode === "apa"
              ? "_APA_layout.docx"
              : "_MLA_layout.docx";
          a.download = file.name.replace(/\.docx$/i, suffix);
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);

          showStatus("Formatted .docx downloaded.", "success");
        } catch (err) {
          console.error(err);
          showStatus(
            "Failed to generate a valid .docx file. Please check the console for details.",
            "error"
          );
        }
      };
    } else {
      downloadSection.classList.add("hidden");
    }
  }

  // =============== Reference Editor UI ===============

  function renderReferenceEditor(entries) {
    const section = document.getElementById("reference-review");
    const list = document.getElementById("reference-list");
    if (!section || !list) return;

    if (!entries || !entries.length) {
      section.classList.add("hidden");
      list.innerHTML = "";
      return;
    }

    section.classList.remove("hidden");
    list.innerHTML = "";

    entries.forEach((entry, index) => {
      const item = document.createElement("div");
      item.className = "ref-item";

      const title = document.createElement("p");
      title.textContent = `Reference ${index + 1}`;
      title.style.fontWeight = "600";
      item.appendChild(title);

      const orig = document.createElement("p");
      orig.className = "ref-original";
      orig.textContent = entry.originalText;
      item.appendChild(orig);

      const yearLabel = document.createElement("label");
      yearLabel.textContent = "Year (4 digits, or 'no' if not available): ";
      const yearInput = document.createElement("input");
      yearInput.type = "text";
      yearInput.value = entry.guessYear || "";
      yearInput.className = "ref-input-year";
      yearLabel.appendChild(yearInput);
      item.appendChild(yearLabel);

      const formattedLabel = document.createElement("label");
      formattedLabel.className = "ref-label";
      formattedLabel.textContent =
        "Formatted APA/MLA entry (edit as you like):";
      const textarea = document.createElement("textarea");
      textarea.className = "ref-textarea";
      textarea.rows = 3;
      textarea.value = entry.formattedText || entry.originalText;
      formattedLabel.appendChild(textarea);
      item.appendChild(formattedLabel);

      const hint = document.createElement("p");
      hint.className = "ref-hint";
      hint.textContent =
        "Tip: fix authors / year / title / journal here. This text will be used in the exported .docx.";
      item.appendChild(hint);

      const applyBtn = document.createElement("button");
      applyBtn.type = "button";
      applyBtn.textContent = "Use this version in exported file";
      applyBtn.className = "btn-secondary ref-apply-btn";
      applyBtn.onclick = () => {
        const yearVal = yearInput.value.trim();
        const formatted = textarea.value.trim();

        lastReferenceEntries[index].year = yearVal;
        lastReferenceEntries[index].formattedText =
          formatted || lastReferenceEntries[index].originalText;

        showStatus(
          `Reference ${index + 1} updated for export.`,
          "success"
        );
      };
      item.appendChild(applyBtn);

      list.appendChild(item);
    });
  }

  // =============== Reference extraction helpers ===============

  function extractReferenceEntries(plainText, formatMode) {
    const lines = plainText.split(/\r?\n/);
    const idx = findReferenceHeadingIndex(lines, formatMode);
    if (idx === -1) return [];

    const refLines = lines.slice(idx + 1);
    const entries = [];
    let buffer = [];

    refLines.forEach((line) => {
      const trimmed = line.trim();
      if (!trimmed) {
        if (buffer.length) {
          const full = buffer.join(" ").replace(/\s+/g, " ").trim();
          if (full) entries.push(full);
          buffer = [];
        }
      } else {
        buffer.push(trimmed);
      }
    });

    if (buffer.length) {
      const full = buffer.join(" ").replace(/\s+/g, " ").trim();
      if (full) entries.push(full);
    }

    return entries.map((text, i) => ({
      id: i + 1,
      originalText: text,
      guessYear: guessYearFromText(text),
      formattedText: text,
    }));
  }

  function guessYearFromText(text) {
    const m = text.match(/(19|20)\d{2}/);
    return m ? m[0] : "";
  }

  function findReferenceHeadingIndex(lines, formatMode) {
    const keywords =
      formatMode === "mla"
        ? ["works cited", "work cited"]
        : ["references", "reference"];

    for (let i = 0; i < lines.length; i++) {
      const t = lines[i].trim().toLowerCase();
      if (!t) continue;
      for (const kw of keywords) {
        if (t === kw || t === kw + ":" || t === kw + ".") {
          return i;
        }
      }
    }
    return -1;
  }

  function splitIntoParagraphs(text) {
    return text
      .split(/\n{2,}/)
      .map((p) => p.trim())
      .filter(Boolean);
  }

  // =============== docx export ===============

  async function generateFormattedDocx(plainText, formatMode, refEntries) {
    const { Document, Packer, Paragraph, TextRun } = docx;

    const lines = plainText.split(/\r?\n/);
    const idx = findReferenceHeadingIndex(lines, formatMode);

    let bodyText = "";
    let refsText = "";

    if (idx !== -1) {
      bodyText = lines.slice(0, idx).join("\n");
      refsText = lines.slice(idx + 1).join("\n");
    } else {
      bodyText = plainText;
      refsText = "";
    }

    const bodyParagraphs = splitIntoParagraphs(bodyText).map(
      (p) =>
        new Paragraph({
          children: [
            new TextRun({
              text: p,
              font: "Times New Roman",
              size: 24,
            }),
          ],
          spacing: {
            line: 480,
            lineRule: "atLeast",
          },
          indent: {
            firstLine: 720,
          },
          alignment: "left",
        })
    );

    const children = [...bodyParagraphs];

    let refTexts = [];

    if (refEntries && refEntries.length) {
      refTexts = refEntries
        .map((e) => (e.formattedText || e.originalText || "").trim())
        .filter(Boolean);
    } else if (refsText.trim()) {
      refTexts = splitIntoParagraphs(refsText);
    }

    if (refTexts.length) {
      const headingText =
        formatMode === "mla" ? "Works Cited" : "References";

      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: headingText,
              bold: true,
              font: "Times New Roman",
              size: 24,
            }),
          ],
          spacing: {
            line: 480,
            lineRule: "atLeast",
          },
          alignment: "center",
        })
      );

      const refParagraphs = refTexts.map(
        (p) =>
          new Paragraph({
            children: [
              new TextRun({
                text: p,
                font: "Times New Roman",
                size: 24,
              }),
            ],
            spacing: {
              line: 480,
              lineRule: "atLeast",
            },
            indent: {
              firstLine: 0,
              hanging: 720, // 0.5 inch hanging indent
            },
            alignment: "left",
          })
      );

      children.push(...refParagraphs);
    }

    const doc = new Document({
      sections: [
        {
          properties: {
            page: {
              margin: {
                top: 1440,
                bottom: 1440,
                left: 1440,
                right: 1440,
              },
            },
          },
          children,
        },
      ],
    });

    const blob = await Packer.toBlob(doc);
    return blob;
  }

  function normalizeLineSpacing(value) {
    if (value === "double") return "Double";
    if (value === "single") return "Single";
    return value;
  }
})();
