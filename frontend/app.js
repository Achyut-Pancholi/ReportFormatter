/**
 * app.js — Document Formatter frontend logic
 * Multi-step form → JSON → FastAPI /generate → .docx download
 * No AI / No NLP — pure rule-based
 */

const API_BASE = "http://localhost:8000";

// ── Step navigation ────────────────────────────────────────────
let currentStep = 1;
const TOTAL_STEPS = 9;

function goToStep(n) {
  if (n < 1 || n > TOTAL_STEPS) return;
  document.querySelectorAll(".form-section").forEach(s => s.classList.remove("active"));
  document.getElementById(`step-${n}`).classList.add("active");

  document.querySelectorAll(".progress-step").forEach((el, i) => {
    el.classList.remove("active", "done");
    const stepNum = i + 1;
    if (stepNum < n) el.classList.add("done");
    else if (stepNum === n) el.classList.add("active");
  });

  document.getElementById("generatePanel").classList.remove("active");
  currentStep = n;
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function nextStep() { goToStep(currentStep + 1); }
function prevStep() { goToStep(currentStep - 1); }

// ── Footer type toggle ─────────────────────────────────────────
function toggleFooterCustom() {
  const type = document.getElementById("footerType").value;
  document.getElementById("footerCustomField").style.display =
    type === "custom" ? "flex" : "none";
}

// ── Build payload from form ────────────────────────────────────
function buildPayload() {
  return {
    pageSetup: {
      leftMargin:   parseFloat(document.getElementById("leftMargin").value),
      rightMargin:  parseFloat(document.getElementById("rightMargin").value),
      topMargin:    parseFloat(document.getElementById("topMargin").value),
      bottomMargin: parseFloat(document.getElementById("bottomMargin").value),
    },
    formatting: {
      fontFamily:            document.getElementById("fontFamily").value,
      fontSize:              parseFloat(document.getElementById("fontSize").value),
      lineSpacing:           parseFloat(document.getElementById("lineSpacing").value),
      paragraphSpacingAfter: parseFloat(document.getElementById("paragraphSpacingAfter").value),
    },
    chapterStyle: {
      chapterNumberFormat:  document.getElementById("chapterNumberFormat").value,
      chapterNumberFontSize: parseFloat(document.getElementById("chapterNumberFontSize").value),
      chapterTitleFontSize:  parseFloat(document.getElementById("chapterTitleFontSize").value),
      chapterTitleAllCaps:   document.getElementById("chapterTitleAllCaps").checked,
    },
    headingStyle: {
      sectionFontSize:    parseFloat(document.getElementById("sectionFontSize").value),
      subsectionFontSize: parseFloat(document.getElementById("subsectionFontSize").value),
    },
    tablesFigures: {
      enableTableNumbering:  document.getElementById("enableTableNumbering").checked,
      enableFigureNumbering: document.getElementById("enableFigureNumbering").checked,
      captionPosition:       document.getElementById("captionPosition").value,
    },
    headerFooter: {
      headerText:       document.getElementById("headerText").value,
      footerType:       document.getElementById("footerType").value,
      footerCustomText: document.getElementById("footerCustomText").value,
    },
    pageNumbering: {
      startFrom:   document.getElementById("numberingStartFrom").value,
      romanStyle:  document.getElementById("romanStyle").value,
      arabicStyle: document.getElementById("arabicStyle").value,
    },
    structure: {
      declaration:          document.getElementById("struct-declaration").checked,
      certificate:          document.getElementById("struct-certificate").checked,
      acknowledgement:      document.getElementById("struct-acknowledgement").checked,
      abstract:             document.getElementById("struct-abstract").checked,
      tableOfContents:      document.getElementById("struct-tableOfContents").checked,
      listOfTables:         document.getElementById("struct-listOfTables").checked,
      listOfFigures:        document.getElementById("struct-listOfFigures").checked,
      listOfAbbreviations:  document.getElementById("struct-listOfAbbreviations").checked,
      chapters:             document.getElementById("struct-chapters").checked,
      references:           document.getElementById("struct-references").checked,
      appendix:             document.getElementById("struct-appendix").checked,
      annexure:             document.getElementById("struct-annexure").checked,
    },
    content: {
      title:            document.getElementById("docTitle").value,
      studentName:      document.getElementById("studentName").value,
      enrollmentNumber: document.getElementById("enrollmentNumber").value,
      bodyText:         document.getElementById("bodyText").value,
    },
  };
}

// ── Summary for the review panel ──────────────────────────────
function buildSummary(payload) {
  const grid = document.getElementById("summaryGrid");
  const items = [
    ["Document Title",    payload.content.title       || "(not set)"],
    ["Student Name",      payload.content.studentName || "(not set)"],
    ["Enrollment No.",    payload.content.enrollmentNumber || "(not set)"],
    ["Font",              `${payload.formatting.fontFamily} ${payload.formatting.fontSize}pt`],
    ["Line Spacing",      `${payload.formatting.lineSpacing}×`],
    ["Margins (L/R/T/B)", `${payload.pageSetup.leftMargin}" / ${payload.pageSetup.rightMargin}" / ${payload.pageSetup.topMargin}" / ${payload.pageSetup.bottomMargin}"`],
    ["Chapter Style",     payload.chapterStyle.chapterNumberFormat],
    ["Footer",            payload.headerFooter.footerType],
    ["Sections included", Object.entries(payload.structure).filter(([,v]) => v).map(([k]) => k).length + " sections"],
  ];
  grid.innerHTML = items.map(([label, val]) => `
    <div class="summary-item">
      <div class="s-label">${label}</div>
      <div class="s-value">${val}</div>
    </div>
  `).join("");
}

// ── Show generate panel ────────────────────────────────────────
function goToGenerate() {
  const payload = buildPayload();
  buildSummary(payload);

  document.querySelectorAll(".form-section").forEach(s => s.classList.remove("active"));
  document.getElementById("generatePanel").classList.add("active");

  // Mark all steps done in progress bar
  document.querySelectorAll(".progress-step").forEach(el => {
    el.classList.remove("active");
    el.classList.add("done");
  });

  hideAllStatus();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function backToForm() {
  document.getElementById("generatePanel").classList.remove("active");
  goToStep(currentStep);
}

// ── Status helpers ─────────────────────────────────────────────
function hideAllStatus() {
  ["statusLoading", "statusSuccess", "statusError"].forEach(id => {
    document.getElementById(id).classList.remove("show");
  });
}

function showStatus(id) {
  hideAllStatus();
  document.getElementById(id).classList.add("show");
}

// ── Generate document ──────────────────────────────────────────
async function generateDocument() {
  const btn = document.getElementById("generateBtn");
  btn.disabled = true;
  hideAllStatus();
  showStatus("statusLoading");

  const payload = buildPayload();

  try {
    const response = await fetch(`${API_BASE}/generate`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });

    if (!response.ok) {
      const errData = await response.json().catch(() => ({ detail: response.statusText }));
      throw new Error(errData.detail || "Unknown server error");
    }

    // Download the blob
    const blob = await response.blob();
    const url  = URL.createObjectURL(blob);

    const link = document.getElementById("downloadLink");
    link.href = url;
    link.download = `${(payload.content.title || "document").replace(/\s+/g, "_")}.docx`;

    showStatus("statusSuccess");
    document.getElementById("downloadHint").style.display = "block";

    // Auto-trigger the download immediately
    link.click();
  } catch (err) {
    document.getElementById("errorMsg").textContent =
      `❌ ${err.message || "Failed to reach the backend. Make sure the server is running at " + API_BASE}`;
    showStatus("statusError");
  } finally {
    btn.disabled = false;
  }
}

// ── Reset to defaults ──────────────────────────────────────────
function resetDefaults() {
  // Page setup
  document.getElementById("leftMargin").value   = "1.25";
  document.getElementById("rightMargin").value  = "0.75";
  document.getElementById("topMargin").value    = "1.0";
  document.getElementById("bottomMargin").value = "1.5";
  // Formatting
  document.getElementById("fontFamily").value            = "Times New Roman";
  document.getElementById("fontSize").value              = "12";
  document.getElementById("lineSpacing").value           = "1.5";
  document.getElementById("paragraphSpacingAfter").value = "9";
  // Chapter
  document.getElementById("chapterNumberFormat").value   = "Chapter - X";
  document.getElementById("chapterNumberFontSize").value = "12";
  document.getElementById("chapterTitleFontSize").value  = "14";
  document.getElementById("chapterTitleAllCaps").checked = true;
  // Headings
  document.getElementById("sectionFontSize").value    = "13";
  document.getElementById("subsectionFontSize").value = "12";
  // Tables & Figures
  document.getElementById("enableTableNumbering").checked  = true;
  document.getElementById("enableFigureNumbering").checked = true;
  document.getElementById("captionPosition").value         = "bottom";
  // Header / Footer
  document.getElementById("headerText").value  = "";
  document.getElementById("footerType").value  = "page_number";
  document.getElementById("footerCustomText").value = "";
  toggleFooterCustom();
  // Page Numbering
  document.getElementById("numberingStartFrom").value = "abstract";
  document.getElementById("romanStyle").value         = "roman";
  document.getElementById("arabicStyle").value        = "arabic";
  // Structure defaults
  const structDefaults = {
    declaration: true, certificate: true, acknowledgement: true,
    abstract: true, tableOfContents: true, listOfTables: false,
    listOfFigures: false, listOfAbbreviations: false, chapters: true,
    references: true, appendix: false, annexure: false,
  };
  Object.entries(structDefaults).forEach(([key, val]) => {
    const el = document.getElementById(`struct-${key}`);
    if (el) el.checked = val;
  });
  // Content
  document.getElementById("docTitle").value        = "";
  document.getElementById("studentName").value     = "";
  document.getElementById("enrollmentNumber").value = "";
  document.getElementById("bodyText").value        = "";

  alert("✅ All fields reset to default values.");
}

// ── Init ───────────────────────────────────────────────────────
document.addEventListener("DOMContentLoaded", () => {
  goToStep(1);
  toggleFooterCustom();
});
