const XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OD_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const IMAGE_HEADER = "Image";
const ANSWER_HEADER = "Please Enter Your Answer (1-10)";
const EXAMPLE_IMAGE_ID = "Example";
const TEMPLATE_FILENAME = "profile-photo-scoring-template.xlsx";

const state = {
  fileName: "",
  workbookBytes: null,
  zip: null,
  sheetPath: "xl/worksheets/sheet1.xml",
  sheetRelsPath: "xl/worksheets/_rels/sheet1.xml.rels",
  drawingPath: "xl/drawings/drawing1.xml",
  drawingRelsPath: "xl/drawings/_rels/drawing1.xml.rels",
  sharedStrings: [],
  records: [],
  recordsById: new Map(),
  progress: null,
  storageKey: "",
  imageUrls: [],
};

const workbookInput = document.querySelector("#workbook-input");
const templateButton = document.querySelector("#template-button");
const uploadPanel = document.querySelector("#upload-panel");
const uploadMessage = document.querySelector("#upload-message");
const scoringShell = document.querySelector("#scoring-shell");
const photo = document.querySelector("#photo");
const emptyState = document.querySelector("#empty-state");
const positionText = document.querySelector("#position-text");
const progressText = document.querySelector("#progress-text");
const meterFill = document.querySelector("#meter-fill");
const imageId = document.querySelector("#image-id");
const imageName = document.querySelector("#image-name");
const scoreButtons = document.querySelector("#score-buttons");
const currentScore = document.querySelector("#current-score");
const previousButton = document.querySelector("#previous-button");
const nextButton = document.querySelector("#next-button");
const exportButton = document.querySelector("#export-button");
const resetButton = document.querySelector("#reset-button");
const saveStatus = document.querySelector("#save-status");
const message = document.querySelector("#message");
const distributionBars = document.querySelector("#distribution-bars");
const distributionTotal = document.querySelector("#distribution-total");

function parseXml(text) {
  return new DOMParser().parseFromString(text, "application/xml");
}

function serializeXml(doc) {
  return new XMLSerializer().serializeToString(doc);
}

function cellName(columnIndex, rowNumber) {
  let col = "";
  let index = columnIndex;
  while (index > 0) {
    const mod = (index - 1) % 26;
    col = String.fromCharCode(65 + mod) + col;
    index = Math.floor((index - mod) / 26);
  }
  return `${col}${rowNumber}`;
}

function columnIndexFromCell(ref) {
  const letters = ref.replace(/[0-9]/g, "");
  return [...letters].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
}

function textContent(node, tagName) {
  const child = node.getElementsByTagNameNS("*", tagName)[0];
  return child ? child.textContent : "";
}

function relationshipMap(xmlText) {
  const doc = parseXml(xmlText);
  const map = new Map();
  [...doc.getElementsByTagNameNS(REL_NS, "Relationship")].forEach((rel) => {
    map.set(rel.getAttribute("Id"), rel.getAttribute("Target"));
  });
  return map;
}

function getSharedStrings(xmlText) {
  const doc = parseXml(xmlText);
  return [...doc.getElementsByTagNameNS(XLSX_NS, "si")].map((si) => {
    const textNodes = [...si.getElementsByTagNameNS(XLSX_NS, "t")];
    return textNodes.map((node) => node.textContent || "").join("");
  });
}

function cellValue(cell, sharedStrings) {
  const value = textContent(cell, "v");
  if (cell.getAttribute("t") === "s") {
    return sharedStrings[Number(value)] || "";
  }
  if (cell.getAttribute("t") === "inlineStr") {
    return textContent(cell, "t");
  }
  return value;
}

function rowValues(row, sharedStrings) {
  const values = {};
  [...row.getElementsByTagNameNS(XLSX_NS, "c")].forEach((cell) => {
    values[columnIndexFromCell(cell.getAttribute("r"))] = cellValue(cell, sharedStrings);
  });
  return values;
}

function drawingAnchors(drawingXml, relsXml) {
  const rels = relationshipMap(relsXml);
  const doc = parseXml(drawingXml);
  return [...doc.getElementsByTagNameNS(DRAWING_NS, "oneCellAnchor")].map((anchor) => {
    const row = Number(textContent(anchor, "row")) + 1;
    const blip = anchor.getElementsByTagNameNS("*", "blip")[0];
    const relId = blip ? blip.getAttributeNS(OD_REL_NS, "embed") || blip.getAttribute("r:embed") : "";
    const target = rels.get(relId) || "";
    return { excelRow: row, mediaPath: `xl/${target.replace("../", "")}` };
  });
}

async function workbookFingerprint(file, bytes) {
  const digest = await crypto.subtle.digest("SHA-256", bytes.slice(0, Math.min(bytes.byteLength, 65536)));
  const prefix = [...new Uint8Array(digest)].slice(0, 8).map((b) => b.toString(16).padStart(2, "0")).join("");
  return `profile-scoring:${file.name}:${file.size}:${file.lastModified}:${prefix}`;
}

function escapeXml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function inlineStringCell(ref, value) {
  return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`;
}

async function createTemplateWorkbook() {
  const zip = new JSZip();
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;
  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  <Relationship Id="rId1" Type="${OD_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="${OD_REL_NS}/extended-properties" Target="docProps/app.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;
  const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${XLSX_NS}" xmlns:r="${OD_REL_NS}">
  <sheets><sheet name="Sample1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`;
  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  <Relationship Id="rId1" Type="${OD_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${XLSX_NS}">
  <cols>
    <col min="1" max="1" width="28" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
    <col min="3" max="3" width="24" customWidth="1"/>
    <col min="4" max="4" width="32" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">${inlineStringCell("A1", "Profile photo scoring template - keep this header row on row 2.")}</row>
    <row r="2">${inlineStringCell("A2", "Image Name")}${inlineStringCell("B2", "Image Id")}${inlineStringCell("C2", IMAGE_HEADER)}${inlineStringCell("D2", ANSWER_HEADER)}</row>
    <row r="3">${inlineStringCell("A3", "example_profile.jpg")}${inlineStringCell("B3", EXAMPLE_IMAGE_ID)}${inlineStringCell("C3", "Insert image here")}</row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>
</worksheet>`;
  const core = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Profile photo scoring template</dc:title>
</cp:coreProperties>`;
  const app = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Profile Photo Scoring</Application>
</Properties>`;

  zip.file("[Content_Types].xml", contentTypes);
  zip.file("_rels/.rels", rootRels);
  zip.file("xl/workbook.xml", workbook);
  zip.file("xl/_rels/workbook.xml.rels", workbookRels);
  zip.file("xl/worksheets/sheet1.xml", sheet);
  zip.file("docProps/core.xml", core);
  zip.file("docProps/app.xml", app);
  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

async function downloadTemplateWorkbook() {
  const blob = await createTemplateWorkbook();
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = TEMPLATE_FILENAME;
  link.click();
  URL.revokeObjectURL(url);
  uploadMessage.textContent = "Template downloaded. Add one embedded image per row in the Image column.";
  uploadMessage.classList.remove("error");
}

function createProgress(records) {
  const randomOrder = records.map((record) => record.record_id);
  const rng = mulberry32(20260822);
  for (let i = randomOrder.length - 1; i > 0; i -= 1) {
    const j = Math.floor(rng() * (i + 1));
    [randomOrder[i], randomOrder[j]] = [randomOrder[j], randomOrder[i]];
  }
  return { random_order: randomOrder, current_index: 0, scores: {}, updated_at: new Date().toISOString() };
}

function mulberry32(seed) {
  return function random() {
    let t = seed += 0x6D2B79F5;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function firstUnscoredIndex(progress) {
  const scores = progress.scores || {};
  const index = progress.random_order.findIndex((recordId) => scores[recordId] == null);
  return index === -1 ? Math.max(progress.random_order.length - 1, 0) : index;
}

function loadProgress(records) {
  const saved = localStorage.getItem(state.storageKey);
  if (saved) {
    const progress = JSON.parse(saved);
    const recordIds = new Set(records.map((record) => record.record_id));
    if (progress.random_order?.every((recordId) => recordIds.has(recordId))) {
      progress.current_index = firstUnscoredIndex(progress);
      return progress;
    }
  }
  return createProgress(records);
}

function saveProgress() {
  state.progress.updated_at = new Date().toISOString();
  localStorage.setItem(state.storageKey, JSON.stringify(state.progress));
  saveStatus.textContent = "Saved locally";
}

async function parseWorkbook(file) {
  const bytes = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(bytes);
  const sharedStringsFile = zip.file("xl/sharedStrings.xml");
  const sharedStrings = sharedStringsFile ? getSharedStrings(await sharedStringsFile.async("text")) : [];
  const sheetXml = await zip.file(state.sheetPath).async("text");
  const drawingFile = zip.file(state.drawingPath);
  const drawingRelsFile = zip.file(state.drawingRelsPath);
  if (!drawingFile || !drawingRelsFile) {
    throw new Error("No embedded images were found. Insert pictures in the Image column before uploading.");
  }
  const drawingXml = await drawingFile.async("text");
  const drawingRelsXml = await drawingRelsFile.async("text");
  const imageByRow = new Map(drawingAnchors(drawingXml, drawingRelsXml).map((anchor) => [anchor.excelRow, anchor.mediaPath]));
  const sheetDoc = parseXml(sheetXml);
  const headerRow = sheetDoc.querySelector('row[r="2"]');
  const headers = rowValues(headerRow, sharedStrings);
  const imageNameCol = Number(Object.keys(headers).find((key) => headers[key] === "Image Name"));
  const imageIdCol = Number(Object.keys(headers).find((key) => headers[key] === "Image Id"));
  const answerCol = Number(Object.keys(headers).find((key) => headers[key] === ANSWER_HEADER));
  if (!imageNameCol || !imageIdCol || !answerCol) {
    throw new Error("Required columns were not found in row 2.");
  }

  const records = [...sheetDoc.getElementsByTagNameNS(XLSX_NS, "row")].slice(2).map((row) => {
    const excelRow = Number(row.getAttribute("r"));
    const values = rowValues(row, sharedStrings);
    const image_id = String(values[imageIdCol] || "");
    const imagePath = imageByRow.get(excelRow);
    if (!image_id || image_id === EXAMPLE_IMAGE_ID || !imagePath) return null;
    const scoreValue = Number(values[answerCol]);
    return {
      record_id: `row-${excelRow}`,
      excel_row: excelRow,
      image_name: String(values[imageNameCol] || ""),
      image_id,
      image_path: imagePath,
      initial_score: Number.isInteger(scoreValue) && scoreValue >= 1 && scoreValue <= 10 ? scoreValue : null,
    };
  }).filter(Boolean);

  return { bytes, zip, sharedStrings, records, answerCol };
}

function currentRecordId() {
  return state.progress.random_order[state.progress.current_index];
}

function currentRecord() {
  return state.recordsById.get(currentRecordId());
}

function scoredCount() {
  return Object.keys(state.progress.scores || {}).length;
}

function scoreDistribution() {
  const counts = Array.from({ length: 10 }, () => 0);
  Object.values(state.progress.scores || {}).forEach((score) => {
    if (Number.isInteger(score) && score >= 1 && score <= 10) counts[score - 1] += 1;
  });
  return counts;
}

function renderDistribution() {
  const counts = scoreDistribution();
  const total = counts.reduce((sum, count) => sum + count, 0);
  const maxCount = Math.max(...counts, 1);
  distributionTotal.textContent = `${total} scored`;
  distributionBars.innerHTML = "";
  counts.forEach((count, index) => {
    const score = index + 1;
    const item = document.createElement("div");
    item.className = "distribution-item";
    item.setAttribute("aria-label", `Score ${score}: ${count}`);
    item.innerHTML = `
      <span class="distribution-histogram" aria-hidden="true">
        <span class="distribution-histogram-bar" style="height: ${Math.round((count / maxCount) * 100)}%"></span>
      </span>
      <span class="distribution-score">${score}</span>
      <span class="distribution-count">${count}</span>
    `;
    distributionBars.appendChild(item);
  });
}

async function imageUrl(record) {
  const imageFile = state.zip.file(record.image_path);
  if (!imageFile) throw new Error(`Missing image: ${record.image_path}`);
  const blob = await imageFile.async("blob");
  const url = URL.createObjectURL(blob);
  state.imageUrls.push(url);
  return url;
}

function renderScoreButtons(record) {
  const selected = state.progress.scores[record.record_id];
  scoreButtons.innerHTML = "";
  for (let score = 1; score <= 10; score += 1) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "score-button";
    button.textContent = String(score);
    button.setAttribute("aria-label", `Score ${score}`);
    if (score === selected) button.classList.add("selected");
    button.addEventListener("click", () => saveScore(record.record_id, score));
    scoreButtons.appendChild(button);
  }
  currentScore.textContent = selected ? `Current score: ${selected}` : "No score yet";
}

async function render() {
  if (!state.progress || state.records.length === 0) return;
  const index = state.progress.current_index;
  const record = currentRecord();
  if (!record) return;
  photo.src = await imageUrl(record);
  photo.style.display = "block";
  emptyState.textContent = "";
  positionText.textContent = `${index + 1} / ${state.records.length}`;
  imageId.textContent = record.image_id;
  imageName.textContent = record.image_name;
  const scored = scoredCount();
  const remaining = Math.max(state.records.length - scored, 0);
  progressText.textContent = `${scored} scored, ${remaining} remaining`;
  meterFill.style.width = state.records.length ? `${Math.round((scored / state.records.length) * 100)}%` : "0%";
  previousButton.disabled = index <= 0;
  nextButton.disabled = index >= state.records.length - 1;
  renderDistribution();
  renderScoreButtons(record);
}

async function saveScore(recordId, score) {
  state.progress.scores[recordId] = score;
  state.progress.current_index = Math.min(state.progress.current_index + 1, state.progress.random_order.length - 1);
  saveProgress();
  message.textContent = `Saved score ${score}.`;
  await render();
}

async function move(delta) {
  state.progress.current_index = Math.max(0, Math.min(state.progress.current_index + delta, state.records.length - 1));
  saveProgress();
  await render();
}

function ensureCell(doc, row, cellRef) {
  let cell = row.querySelector(`c[r="${cellRef}"]`);
  if (cell) return cell;
  cell = doc.createElementNS(XLSX_NS, "c");
  cell.setAttribute("r", cellRef);
  row.appendChild(cell);
  return cell;
}

function setNumericCell(doc, row, cellRef, value) {
  const cell = ensureCell(doc, row, cellRef);
  cell.removeAttribute("t");
  let valueNode = cell.getElementsByTagNameNS(XLSX_NS, "v")[0];
  if (!valueNode) {
    valueNode = doc.createElementNS(XLSX_NS, "v");
    cell.appendChild(valueNode);
  }
  valueNode.textContent = String(value);
}

function clearCell(cell) {
  [...cell.getElementsByTagNameNS(XLSX_NS, "v")].forEach((node) => node.remove());
}

async function exportWorkbook() {
  const zip = await JSZip.loadAsync(state.workbookBytes.slice(0));
  const sheetText = await zip.file(state.sheetPath).async("text");
  const doc = parseXml(sheetText);
  const rowByNumber = new Map([...doc.getElementsByTagNameNS(XLSX_NS, "row")].map((row) => [Number(row.getAttribute("r")), row]));
  state.records.forEach((record) => {
    const row = rowByNumber.get(record.excel_row);
    if (!row) return;
    const cellRef = cellName(state.answerCol, record.excel_row);
    const score = state.progress.scores[record.record_id];
    if (Number.isInteger(score) && score >= 1 && score <= 10) {
      setNumericCell(doc, row, cellRef, score);
    } else {
      const cell = row.querySelector(`c[r="${cellRef}"]`);
      if (cell) clearCell(cell);
    }
  });
  zip.file(state.sheetPath, serializeXml(doc));
  const blob = await zip.generateAsync({ type: "blob" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  const scored = scoredCount();
  const timestamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, "");
  link.href = url;
  link.download = `scored-progress-${scored}-of-${state.records.length}-${timestamp}.xlsx`;
  link.click();
  URL.revokeObjectURL(url);
  message.textContent = `Exported ${scored} of ${state.records.length}.`;
}

async function handleWorkbook(file) {
  uploadMessage.textContent = "Reading workbook...";
  const parsed = await parseWorkbook(file);
  state.fileName = file.name;
  state.workbookBytes = parsed.bytes;
  state.zip = parsed.zip;
  state.records = parsed.records;
  state.recordsById = new Map(parsed.records.map((record) => [record.record_id, record]));
  state.answerCol = parsed.answerCol;
  state.storageKey = await workbookFingerprint(file, parsed.bytes);
  state.progress = loadProgress(parsed.records);
  saveProgress();
  uploadPanel.classList.add("hidden");
  scoringShell.classList.remove("hidden");
  exportButton.disabled = false;
  resetButton.disabled = false;
  message.textContent = "Progress saves in this browser after every score.";
  await render();
}

async function resetProgress() {
  if (!state.records.length) return;
  if (!confirm("Start over for this workbook? This clears saved scores in this browser.")) return;
  state.progress = createProgress(state.records);
  saveProgress();
  await render();
}

workbookInput.addEventListener("change", async (event) => {
  const file = event.target.files[0];
  if (!file) return;
  try {
    await handleWorkbook(file);
  } catch (error) {
    uploadMessage.textContent = error.message;
    uploadMessage.classList.add("error");
  }
});

previousButton.addEventListener("click", () => move(-1));
nextButton.addEventListener("click", () => move(1));
exportButton.addEventListener("click", exportWorkbook);
resetButton.addEventListener("click", resetProgress);
templateButton.addEventListener("click", downloadTemplateWorkbook);
