const state = {
  sessionId: null,
  filename: "",
  sheets: [],
  activeSheetName: "",
  nameCol: "",
  codeCol: "",
  gradeCol: "",
  students: [], // { row_index, code, name, grade, confidence, note, paperName }
  currentIdx: 0,
  photoFile: null,
  photoUrl: null,
  zoom: 1,
  rotation: 0,
  settings: {
    apiKey: localStorage.getItem("massar_gemini_key") || "",
    maxGrade: Number(localStorage.getItem("massar_max_grade") || 20),
    voiceLang: localStorage.getItem("massar_voice_lang") || "ar-MA",
  },
};

const $ = (id) => document.getElementById(id);

// --- Stepper Navigation ---
function goStep(stepNum) {
  [1, 2, 3].forEach((n) => {
    $(`step-${n}`).classList.toggle("hidden", n !== stepNum);
    const btn = document.querySelector(`.step[data-step="${n}"]`);
    btn.classList.toggle("active", n === stepNum);
    if (n < stepNum) btn.classList.add("done");
    else btn.classList.remove("done");
  });
  if (stepNum === 2) {
    renderPhotoTable();
    renderFullTable();
    renderSpotlight();
    updateCounters();
  } else if (stepNum === 3) {
    renderExportStats();
  }
}

document.querySelectorAll(".step").forEach((btn) => {
  btn.addEventListener("click", () => {
    if (!btn.disabled) goStep(Number(btn.dataset.step));
  });
});

// --- Excel Upload & Parsing ---
const dropzone = $("excel-dropzone");
const excelInput = $("excel-input");

dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropzone.classList.add("dragover");
});
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  if (e.dataTransfer.files[0]) uploadExcel(e.dataTransfer.files[0]);
});
excelInput.addEventListener("change", () => {
  if (excelInput.files[0]) uploadExcel(excelInput.files[0]);
});
$("btn-change-file").addEventListener("click", () => excelInput.click());

async function uploadExcel(file) {
  const fd = new FormData();
  fd.append("file", file);

  try {
    const res = await fetch("/api/parse-excel", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Upload failed");

    state.sessionId = data.session_id;
    state.filename = data.filename;
    state.sheets = data.sheets;

    $("file-name-label").textContent = data.filename;
    $("excel-config").classList.remove("hidden");

    const sheetSel = $("select-sheet");
    sheetSel.innerHTML = data.sheets
      .map((s) => `<option value="${esc(s.name)}">${esc(s.name)} (${s.rows.length} rows)</option>`)
      .join("");

    applySheet(data.sheets[0].name);
  } catch (err) {
    alert("Error reading Excel: " + err.message);
  }
}

function getActiveSheet() {
  return state.sheets.find((s) => s.name === state.activeSheetName) || state.sheets[0];
}

function applySheet(sheetName) {
  state.activeSheetName = sheetName;
  const sheet = getActiveSheet();
  if (!sheet) return;

  $("input-header-row").value = sheet.header_row;
  $("student-count-badge").textContent = `${sheet.rows.length} students`;

  const colOpts = sheet.columns
    .map((c) => `<option value="${c.letter}">${c.letter}: ${esc(c.header)}</option>`)
    .join("");

  $("select-name-col").innerHTML = colOpts;
  $("select-code-col").innerHTML = `<option value="">(None)</option>` + colOpts;
  $("select-grade-col").innerHTML = colOpts;

  if (sheet.detected_name_col) $("select-name-col").value = sheet.detected_name_col;
  if (sheet.detected_code_col) $("select-code-col").value = sheet.detected_code_col;

  const defaultGrade =
    sheet.detected_grade_cols[0] ||
    (sheet.columns.find((c) => c.letter !== sheet.detected_name_col && c.letter !== sheet.detected_code_col)?.letter || "");
  if (defaultGrade) $("select-grade-col").value = defaultGrade;

  updateConfigPreview();
}

$("select-sheet").addEventListener("change", (e) => applySheet(e.target.value));
["select-name-col", "select-code-col", "select-grade-col"].forEach((id) => {
  $(id).addEventListener("change", updateConfigPreview);
});

$("btn-reparse").addEventListener("click", async () => {
  const fd = new FormData();
  fd.append("session_id", state.sessionId);
  fd.append("sheet_name", state.activeSheetName);
  fd.append("header_row", $("input-header-row").value);
  const res = await fetch("/api/reparse-sheet", { method: "POST", body: fd });
  const sheet = await res.json();
  if (!res.ok) return alert(sheet.detail || "Failed to re-parse");
  const idx = state.sheets.findIndex((s) => s.name === sheet.name);
  if (idx >= 0) state.sheets[idx] = sheet;
  applySheet(sheet.name);
});

function updateConfigPreview() {
  const sheet = getActiveSheet();
  state.nameCol = $("select-name-col").value;
  state.codeCol = $("select-code-col").value;
  state.gradeCol = $("select-grade-col").value;

  const preview = sheet.rows.slice(0, 3).map((r) => {
    const name = r.cells[state.nameCol] || "—";
    const grade = r.cells[state.gradeCol];
    return `<span class="badge badge-blue" dir="auto">${esc(name)}${grade !== "" ? `: ${grade}` : ""}</span>`;
  });
  $("preview-rows").innerHTML = preview.join("") || `<span class="muted">No rows found</span>`;
}

$("btn-go-step2").addEventListener("click", () => {
  const sheet = getActiveSheet();
  state.students = sheet.rows.map((r) => ({
    row_index: r.row_index,
    code: state.codeCol ? String(r.cells[state.codeCol] ?? "") : "",
    name: String(r.cells[state.nameCol] ?? ""),
    grade: r.cells[state.gradeCol] ?? "",
    confidence: "",
    note: "",
    paperName: "",
  }));
  state.currentIdx = 0;

  document.querySelector('.step[data-step="2"]').disabled = false;
  document.querySelector('.step[data-step="3"]').disabled = false;
  goStep(2);
});

// --- Mode Tabs ---
document.querySelectorAll(".mode-tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".mode-tab").forEach((t) => t.classList.remove("active"));
    tab.classList.add("active");
    const mode = tab.dataset.mode;
    ["photo", "numpad", "table"].forEach((m) => {
      $(`mode-${m}`).classList.toggle("hidden", m !== mode);
    });
    if (mode === "photo") renderPhotoTable();
    if (mode === "numpad") renderSpotlight();
    if (mode === "table") renderFullTable();
  });
});

function updateCounters() {
  const filled = state.students.filter((s) => String(s.grade).trim() !== "").length;
  $("filled-counter").textContent = `${filled} / ${state.students.length} filled`;
}

// --- MODE A: Photo Viewer & AI OCR ---
$("photo-input").addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (!file) return;
  state.photoFile = file;
  if (state.photoUrl) URL.revokeObjectURL(state.photoUrl);
  state.photoUrl = URL.createObjectURL(file);
  state.zoom = 1;
  state.rotation = 0;

  $("photo-empty").classList.add("hidden");
  $("photo-img").src = state.photoUrl;
  $("photo-img").classList.remove("hidden");
  $("numpad-photo-img").src = state.photoUrl;
  $("btn-run-ocr").disabled = false;
  applyPhotoTransform();
});

function applyPhotoTransform() {
  $("photo-img").style.transform = `scale(${state.zoom}) rotate(${state.rotation}deg)`;
}
$("btn-zoom-in").addEventListener("click", () => { state.zoom = Math.min(3, state.zoom + 0.25); applyPhotoTransform(); });
$("btn-zoom-out").addEventListener("click", () => { state.zoom = Math.max(0.5, state.zoom - 0.25); applyPhotoTransform(); });
$("btn-rotate").addEventListener("click", () => { state.rotation = (state.rotation + 90) % 360; applyPhotoTransform(); });

$("btn-run-ocr").addEventListener("click", async () => {
  if (!state.photoFile) return;
  if (!state.settings.apiKey) {
    $("settings-modal").classList.remove("hidden");
    alert("Please enter your Gemini API Key in Settings first (free from Google AI Studio).");
    return;
  }

  const btn = $("btn-run-ocr");
  btn.disabled = true;
  $("ocr-status").textContent = "Reading handwriting & matching students...";

  const fd = new FormData();
  fd.append("image", state.photoFile);
  fd.append("students_json", JSON.stringify(state.students.map((s) => ({
    row_index: s.row_index,
    code: s.code,
    name: s.name,
  }))));
  fd.append("api_key", state.settings.apiKey);
  fd.append("max_grade", String(state.settings.maxGrade));

  try {
    const res = await fetch("/api/ocr-grades", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "OCR failed");

    let matchedCount = 0;
    const byRow = new Map(state.students.map((s) => [s.row_index, s]));
    for (const m of data.matches || []) {
      const st = byRow.get(m.row_index);
      if (st) {
        st.grade = m.grade ?? "";
        st.confidence = m.confidence || "medium";
        st.paperName = m.paper_name || "";
        st.note = m.note || "";
        matchedCount++;
      }
    }

    const alertBox = $("ocr-alert");
    alertBox.textContent = `AI matched ${matchedCount} students. Please double-check any yellow-highlighted rows before downloading.`;
    alertBox.classList.remove("hidden");

    const unmatched = data.unmatched || [];
    if (unmatched.length) {
      $("unmatched-list").innerHTML = unmatched
        .map((u) => `<li><strong>${esc(u.paper_name)}</strong>: ${esc(u.paper_grade_raw)} (${esc(u.note)})</li>`)
        .join("");
      $("unmatched-box").classList.remove("hidden");
    } else {
      $("unmatched-box").classList.add("hidden");
    }

    renderPhotoTable();
    updateCounters();
    $("ocr-status").textContent = "Done!";
  } catch (err) {
    $("ocr-status").textContent = "";
    alert("AI Scan Error: " + err.message);
  } finally {
    btn.disabled = false;
  }
});

$("photo-search").addEventListener("input", renderPhotoTable);

function renderPhotoTable() {
  const q = $("photo-search").value.trim().toLowerCase();
  const tbody = $("photo-table-body");
  tbody.innerHTML = "";

  state.students.forEach((s, idx) => {
    if (q && !s.name.toLowerCase().includes(q) && !s.code.toLowerCase().includes(q)) return;
    const tr = document.createElement("tr");
    if (s.confidence === "low" || s.confidence === "medium") tr.classList.add("row-uncertain");

    const badge = s.confidence
      ? `<span class="badge ${s.confidence === "high" ? "badge-green" : "badge-amber"}" title="${esc(s.note)}">${s.confidence}</span>`
      : `<span class="muted small">—</span>`;

    tr.innerHTML = `
      <td>${idx + 1}</td>
      <td>
        <div dir="auto"><strong>${esc(s.name)}</strong></div>
        ${s.paperName ? `<div class="muted small" dir="auto">Paper: ${esc(s.paperName)}</div>` : ""}
      </td>
      <td><input type="text" class="cell-grade-input" value="${esc(s.grade)}" data-idx="${idx}" /></td>
      <td>${badge}</td>
    `;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll(".cell-grade-input").forEach((inp) => {
    inp.addEventListener("input", (e) => {
      state.students[Number(e.target.dataset.idx)].grade = e.target.value;
      updateCounters();
    });
  });
}

// --- MODE B: Fast Numpad & Voice ---
function renderSpotlight() {
  if (!state.students.length) return;
  const s = state.students[state.currentIdx];
  $("numpad-pos").textContent = `Student ${state.currentIdx + 1} of ${state.students.length}`;
  $("spotlight-code").textContent = s.code ? `Code: ${s.code}` : `Row #${s.row_index}`;
  $("spotlight-name").textContent = s.name || "—";
  $("numpad-input").value = s.grade ?? "";
  $("numpad-input").focus();
}

function saveSpotlightAndMove(delta) {
  if (!state.students.length) return;
  state.students[state.currentIdx].grade = $("numpad-input").value.trim();
  updateCounters();
  const next = state.currentIdx + delta;
  if (next >= 0 && next < state.students.length) {
    state.currentIdx = next;
    renderSpotlight();
  }
}

$("numpad-input").addEventListener("input", (e) => {
  if (state.students[state.currentIdx]) {
    state.students[state.currentIdx].grade = e.target.value;
    updateCounters();
  }
});

$("numpad-input").addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    saveSpotlightAndMove(1);
  } else if (e.key === "ArrowUp") {
    e.preventDefault();
    saveSpotlightAndMove(-1);
  } else if (e.key === "ArrowDown") {
    e.preventDefault();
    saveSpotlightAndMove(1);
  }
});

$("btn-prev-student").addEventListener("click", () => saveSpotlightAndMove(-1));
$("btn-next-student").addEventListener("click", () => saveSpotlightAndMove(1));
$("btn-jump-missing").addEventListener("click", () => {
  const idx = state.students.findIndex((s, i) => i > state.currentIdx && String(s.grade).trim() === "");
  const fallback = idx >= 0 ? idx : state.students.findIndex((s) => String(s.grade).trim() === "");
  if (fallback >= 0) {
    state.currentIdx = fallback;
    renderSpotlight();
  } else {
    alert("All students have a grade entered!");
  }
});

$("btn-toggle-side-photo").addEventListener("click", () => {
  if (!state.photoUrl) return alert("Upload a photo in the Photo Scanner tab first.");
  $("numpad-photo-side").classList.toggle("hidden");
});
$("btn-hide-side-photo").addEventListener("click", () => $("numpad-photo-side").classList.add("hidden"));

document.querySelectorAll(".num-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    const inp = $("numpad-input");
    if (btn.dataset.action === "backspace") {
      inp.value = inp.value.slice(0, -1);
    } else if (btn.dataset.num !== undefined) {
      if (btn.dataset.num === "." && inp.value.includes(".")) return;
      inp.value += btn.dataset.num;
    }
    inp.dispatchEvent(new Event("input"));
    inp.focus();
  });
});

document.querySelectorAll(".chip-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    const inp = $("numpad-input");
    if (btn.dataset.dec) {
      const base = parseInt(inp.value || "0", 10);
      inp.value = String((isNaN(base) ? 0 : base) + parseFloat(btn.dataset.dec));
    } else if (btn.dataset.action === "abs") {
      inp.value = "ABS";
    } else if (btn.dataset.action === "clear") {
      inp.value = "";
    }
    inp.dispatchEvent(new Event("input"));
    inp.focus();
  });
});

// Voice Recognition (Web Speech API)
let recognition = null;
$("btn-voice").addEventListener("click", () => {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) {
    alert("Voice input is supported in Chrome or Microsoft Edge.");
    return;
  }
  if (recognition) {
    recognition.stop();
    return;
  }
  recognition = new SR();
  recognition.lang = state.settings.voiceLang || "ar-MA";
  recognition.interimResults = false;
  recognition.maxAlternatives = 1;

  $("btn-voice").classList.add("listening");
  $("voice-label").textContent = "Listening...";

  recognition.onresult = (event) => {
    const transcript = event.results[0][0].transcript;
    const parsed = parseSpokenGrade(transcript);
    $("voice-feedback").textContent = `Heard: "${transcript}" → ${parsed ?? "Could not parse number"}`;
    if (parsed !== null) {
      $("numpad-input").value = String(parsed);
      $("numpad-input").dispatchEvent(new Event("input"));
      setTimeout(() => saveSpotlightAndMove(1), 450);
    }
  };
  recognition.onerror = (e) => {
    $("voice-feedback").textContent = `Voice error: ${e.error}`;
  };
  recognition.onend = () => {
    $("btn-voice").classList.remove("listening");
    $("voice-label").textContent = "Speak";
    recognition = null;
  };
  recognition.start();
});

function parseSpokenGrade(text) {
  let t = text.toLowerCase().replace(/,/g, ".").trim();
  if (/absent|غائب|غياب|abs/.test(t)) return "ABS";
  const numMatch = t.match(/\d+(\.\d+)?/);
  if (numMatch) {
    let val = parseFloat(numMatch[0]);
    if (/ونص|et demi|half/.test(t) && Number.isInteger(val)) val += 0.5;
    if (/وربع|et quart/.test(t) && Number.isInteger(val)) val += 0.25;
    return val;
  }
  return null;
}

// --- MODE C: Full Table ---
$("table-search").addEventListener("input", renderFullTable);
$("filter-missing").addEventListener("change", renderFullTable);

function renderFullTable() {
  const q = $("table-search").value.trim().toLowerCase();
  const onlyMissing = $("filter-missing").checked;
  const tbody = $("full-table-body");
  tbody.innerHTML = "";

  state.students.forEach((s, idx) => {
    const isMissing = String(s.grade).trim() === "";
    if (onlyMissing && !isMissing) return;
    if (q && !s.name.toLowerCase().includes(q) && !s.code.toLowerCase().includes(q)) return;

    const tr = document.createElement("tr");
    if (isMissing) tr.classList.add("row-missing");
    tr.innerHTML = `
      <td>${idx + 1}</td>
      <td><code>${esc(s.code || "—")}</code></td>
      <td dir="auto"><strong>${esc(s.name)}</strong></td>
      <td><input type="text" class="cell-grade-input" value="${esc(s.grade)}" data-idx="${idx}" /></td>
      <td>${isMissing ? `<span class="badge badge-red">Missing</span>` : `<span class="badge badge-green">OK</span>`}</td>
    `;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll(".cell-grade-input").forEach((inp) => {
    inp.addEventListener("input", (e) => {
      state.students[Number(e.target.dataset.idx)].grade = e.target.value;
      updateCounters();
    });
  });
}

// --- STEP 3: Review & Export ---
$("btn-go-step3").addEventListener("click", () => goStep(3));
$("btn-back-step2").addEventListener("click", () => goStep(2));

function renderExportStats() {
  const total = state.students.length;
  const filled = state.students.filter((s) => String(s.grade).trim() !== "").length;
  const missing = total - filled;
  const outOfRange = state.students.filter((s) => {
    const n = Number(String(s.grade).replace(",", "."));
    return !isNaN(n) && String(s.grade).trim() !== "" && (n < 0 || n > state.settings.maxGrade);
  });

  $("export-stats").innerHTML = `
    <div class="stat-box"><div class="stat-val">${total}</div><div class="stat-lbl">Total Students</div></div>
    <div class="stat-box"><div class="stat-val" style="color:var(--success)">${filled}</div><div class="stat-lbl">Grades Entered</div></div>
    <div class="stat-box"><div class="stat-val" style="color:var(--warn)">${missing}</div><div class="stat-lbl">Missing</div></div>
    <div class="stat-box"><div class="stat-val" style="color:var(--danger)">${outOfRange.length}</div><div class="stat-lbl">Out of Range (0–${state.settings.maxGrade})</div></div>
  `;

  const warnEl = $("export-warnings");
  if (outOfRange.length > 0) {
    warnEl.textContent = `Warning: ${outOfRange.length} grade(s) are outside 0–${state.settings.maxGrade}: ${outOfRange.map((s) => s.name).join(", ")}`;
    warnEl.classList.remove("hidden");
  } else {
    warnEl.classList.add("hidden");
  }
}

$("btn-download-excel").addEventListener("click", async () => {
  const payload = {
    session_id: state.sessionId,
    filename: state.filename,
    sheet_name: state.activeSheetName,
    updates: state.students.map((s) => ({
      row_index: s.row_index,
      col_letter: state.gradeCol,
      value: s.grade,
    })),
  };

  const res = await fetch("/api/export-excel", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    return alert("Export failed: " + (err.detail || res.statusText));
  }

  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `filled_${state.filename}`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
});

// --- Settings Modal ---
$("btn-settings").addEventListener("click", () => {
  $("setting-api-key").value = state.settings.apiKey;
  $("setting-max-grade").value = state.settings.maxGrade;
  $("setting-voice-lang").value = state.settings.voiceLang;
  $("settings-modal").classList.remove("hidden");
});
$("btn-close-settings").addEventListener("click", () => $("settings-modal").classList.add("hidden"));
$("btn-save-settings").addEventListener("click", () => {
  state.settings.apiKey = $("setting-api-key").value.trim();
  state.settings.maxGrade = Number($("setting-max-grade").value || 20);
  state.settings.voiceLang = $("setting-voice-lang").value;
  localStorage.setItem("massar_gemini_key", state.settings.apiKey);
  localStorage.setItem("massar_max_grade", String(state.settings.maxGrade));
  localStorage.setItem("massar_voice_lang", state.settings.voiceLang);
  $("settings-modal").classList.add("hidden");
});

function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
