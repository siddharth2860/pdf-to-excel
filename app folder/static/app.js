const dropZone   = document.getElementById("dropZone");
const fileInput  = document.getElementById("fileInput");
const dropText   = document.getElementById("dropText");
const pagesInput = document.getElementById("pagesInput");
const submitBtn  = document.getElementById("submitBtn");
const statusDiv  = document.getElementById("status");
const MAX_BYTES  = 10 * 1024 * 1024;   // 10 MB

let selectedFile = null;

// ── Drag & drop ──────────────────────────────
dropZone.addEventListener("click", () => fileInput.click());

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("drag-over");
});

dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("drag-over");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("drag-over");
  const file = e.dataTransfer.files[0];
  if (file) setFile(file);
});

fileInput.addEventListener("change", () => {
  if (fileInput.files[0]) setFile(fileInput.files[0]);
});

function setFile(file) {
  if (!file.name.toLowerCase().endsWith(".pdf")) {
    showStatus("error", "Please select a PDF file.");
    return;
  }
  if (file.size > MAX_BYTES) {
    showStatus("error", "PDF exceeds the 10 MB size limit.");
    return;
  }
  selectedFile = file;
  dropText.innerHTML =
    `<strong>${file.name}</strong> (${(file.size / 1024).toFixed(0)} KB) &nbsp;` +
    `<span class="link">change</span>`;
  dropZone.classList.add("has-file");
  clearStatus();
  updateSubmitBtn();
}

// ── Enable button only when file + pages both present ──
pagesInput.addEventListener("input", updateSubmitBtn);

function updateSubmitBtn() {
  submitBtn.disabled = !(selectedFile && pagesInput.value.trim());
}

// ── Form submit ──────────────────────────────
document.getElementById("extractForm").addEventListener("submit", async (e) => {
  e.preventDefault();

  if (!selectedFile || !pagesInput.value.trim()) return;

  showStatus("loading", "Extracting tables — this may take a few seconds…");
  submitBtn.disabled = true;

  const formData = new FormData();
  formData.append("file", selectedFile);
  formData.append("pages", pagesInput.value.trim());

  try {
    const response = await fetch("/extract", {
      method: "POST",
      body: formData,
    });

    if (!response.ok) {
      const err = await response.json().catch(() => ({}));
      showStatus("error", err.detail || `Server error (${response.status}).`);
      return;
    }

    // Trigger download
    const blob      = await response.blob();
    const url       = URL.createObjectURL(blob);
    const a         = document.createElement("a");
    const stem      = selectedFile.name.replace(/\.pdf$/i, "");
    a.href          = url;
    a.download      = `${stem}_extracted.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    showStatus("success", "Done! Your Excel file is downloading.");

  } catch (err) {
    showStatus("error", `Network error: ${err.message}`);
  } finally {
    submitBtn.disabled = false;
  }
});

// ── Helpers ──────────────────────────────────
function showStatus(type, message) {
  statusDiv.className = `status ${type}`;
  statusDiv.textContent = message;
}

function clearStatus() {
  statusDiv.className = "status hidden";
  statusDiv.textContent = "";
}
