const state = {
  records: [],
  recordsById: new Map(),
  progress: null,
  total: 0,
};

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
const templateButton = document.querySelector("#template-button");
const saveStatus = document.querySelector("#save-status");
const message = document.querySelector("#message");
const distributionBars = document.querySelector("#distribution-bars");
const distributionTotal = document.querySelector("#distribution-total");

function showMessage(text, isError = false) {
  message.textContent = text;
  message.title = "";
  message.classList.toggle("error", isError);
}

function setSaveStatus(text) {
  saveStatus.textContent = text;
}

async function requestJson(url, options = {}) {
  const response = await fetch(url, {
    headers: { "Content-Type": "application/json" },
    ...options,
  });
  const payload = await response.json();
  if (!response.ok) {
    throw new Error(payload.error || "Request failed");
  }
  return payload;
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
    if (Number.isInteger(score) && score >= 1 && score <= 10) {
      counts[score - 1] += 1;
    }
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
    item.innerHTML = `
      <span class="distribution-histogram" aria-hidden="true">
        <span class="distribution-histogram-bar" style="height: ${Math.round((count / maxCount) * 100)}%"></span>
      </span>
      <span class="distribution-score">${score}</span>
      <span class="distribution-count">${count}</span>
    `;
    item.setAttribute("aria-label", `Score ${score}: ${count}`);
    distributionBars.appendChild(item);
  });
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
    if (score === selected) {
      button.classList.add("selected");
    }
    button.addEventListener("click", () => saveScore(record.record_id, score));
    scoreButtons.appendChild(button);
  }
  currentScore.textContent = selected ? `Current score: ${selected}` : "No score yet";
}

function render() {
  if (!state.progress || state.records.length === 0) {
    emptyState.textContent = "No scoring records found.";
    photo.style.display = "none";
    return;
  }

  const index = state.progress.current_index;
  const record = currentRecord();
  if (!record) {
    emptyState.textContent = "This record could not be loaded.";
    photo.style.display = "none";
    return;
  }

  photo.src = record.image_url;
  photo.style.display = "block";
  emptyState.textContent = "";
  positionText.textContent = `${index + 1} / ${state.total}`;
  imageId.textContent = record.image_id;
  imageName.textContent = record.image_name;

  const scored = scoredCount();
  const remaining = Math.max(state.total - scored, 0);
  progressText.textContent = `${scored} scored, ${remaining} remaining`;
  meterFill.style.width = state.total > 0 ? `${Math.round((scored / state.total) * 100)}%` : "0%";

  previousButton.disabled = index <= 0;
  nextButton.disabled = index >= state.total - 1;
  renderDistribution();
  renderScoreButtons(record);
}

async function saveCurrentIndex(index) {
  const payload = await requestJson("/api/current-index", {
    method: "POST",
    body: JSON.stringify({ current_index: index }),
  });
  state.progress = payload.progress;
  render();
}

async function saveScore(recordId, score) {
  try {
    setSaveStatus("Saving...");
    const payload = await requestJson("/api/score", {
      method: "POST",
      body: JSON.stringify({
        record_id: recordId,
        score,
        current_index: state.progress.current_index,
      }),
    });
    state.progress = payload.progress;
    setSaveStatus("Saved");
    showMessage(`Saved score ${score}.`);
    render();
  } catch (error) {
    setSaveStatus("Save failed");
    showMessage(error.message, true);
  }
}

async function move(delta) {
  const nextIndex = Math.max(0, Math.min(state.progress.current_index + delta, state.total - 1));
  if (nextIndex === state.progress.current_index) {
    return;
  }
  try {
    await saveCurrentIndex(nextIndex);
    setSaveStatus("Position saved");
  } catch (error) {
    showMessage(error.message, true);
  }
}

async function exportCurrentResults() {
  try {
    exportButton.disabled = true;
    exportButton.textContent = "Exporting...";
    const payload = await requestJson("/api/export", { method: "POST", body: "{}" });
    const outputName = payload.output_path.split(/[/\\]/).pop();
    showMessage(`Exported ${payload.scored} of ${payload.total}: ${outputName}`);
    message.title = payload.output_path;
  } catch (error) {
    showMessage(error.message, true);
  } finally {
    exportButton.disabled = false;
    exportButton.textContent = "Export current results";
  }
}

function downloadTemplateWorkbook() {
  window.location.href = "/api/template";
  showMessage("Downloading Excel template.");
}

async function loadSession() {
  try {
    const payload = await requestJson("/api/session");
    state.records = payload.records;
    state.recordsById = new Map(state.records.map((record) => [record.record_id, record]));
    state.progress = payload.progress;
    state.total = payload.total;
    setSaveStatus("Ready");
    showMessage("Progress saves after every score.");
    render();
  } catch (error) {
    setSaveStatus("Load failed");
    showMessage(error.message, true);
  }
}

previousButton.addEventListener("click", () => move(-1));
nextButton.addEventListener("click", () => move(1));
exportButton.addEventListener("click", exportCurrentResults);
templateButton.addEventListener("click", downloadTemplateWorkbook);

loadSession();
