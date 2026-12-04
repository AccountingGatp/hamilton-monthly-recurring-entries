const form = document.querySelector("#review-form");
const status = document.querySelector("#status");
const results = document.querySelector("#results");
const download = document.querySelector("#download");
const runButton = document.querySelector("#run");
const exceptions = document.querySelector("#exceptions");
const draftedStatus = "Draft generated";
const fileInputs = ["schedule", "chart"].map(name => form.elements.namedItem(name));

let worker;
let sequence = 0;
let displayedRows = [];
let downloadUrl;
let running = false;
const pending = new Map();

function request(body, buffers) {
  if (!worker) {
    worker = new Worker("/worker.js", { type: "module" });
    worker.onmessage = ({ data }) => {
      const task = pending.get(data.id);
      if (!task) return;
      pending.delete(data.id);
      if (data.error) task.reject(new Error(data.error));
      else task.resolve(data);
    };
    worker.onerror = () => {
      for (const task of pending.values()) task.reject(new Error("Could not load the review engine. Reload and try again."));
      pending.clear();
      worker.terminate();
      worker = undefined;
    };
  }
  const id = ++sequence;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    worker.postMessage({ id, ...body }, buffers);
  });
}

function report(message, error = false) {
  status.textContent = message;
  status.toggleAttribute("data-error", error);
}

function clearResults() {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = undefined;
  download.removeAttribute("href");
  download.hidden = true;
  results.hidden = true;
  displayedRows = [];
  document.querySelector("#rows").replaceChildren();
}

form.addEventListener("change", () => {
  if (!running) {
    clearResults();
    report("");
  }
});

function renderRows() {
  const fragment = document.createDocumentFragment();
  for (const row of displayedRows) {
    const exception = row[5] !== draftedStatus;
    if (exceptions.checked && !exception) continue;
    const tr = document.createElement("tr");
    tr.toggleAttribute("data-exception", exception);
    for (const value of row) {
      const td = document.createElement("td");
      td.textContent = value ?? "—";
      tr.append(td);
    }
    fragment.append(tr);
  }
  document.querySelector("#rows").replaceChildren(fragment);
}

exceptions.addEventListener("change", renderRows);
form.addEventListener("submit", async event => {
  event.preventDefault();
  if (running) return;
  const files = fileInputs.map(input => input.files[0]);
  if (files.some(file => !file || !file.name.toLowerCase().endsWith(".xlsx"))) {
    report("Select two .xlsx workbooks.", true);
    return;
  }
  const month = form.elements.namedItem("month").value;
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) {
    report("Select a posting month.", true);
    return;
  }
  const reuseLatest = form.elements.namedItem("reuse-latest").checked;
  clearResults();
  running = true;
  const controls = [...form.querySelectorAll("input, select, button")];
  controls.forEach(control => { control.disabled = true; });
  runButton.textContent = "Generating…";
  report("Reading the schedule and GL account list…");
  try {
    const buffers = await Promise.all(files.map(file => file.arrayBuffer()));
    const { details, rows, zip } = await request(
      { buffers, names: files.map(file => file.name), month, reuseLatest }, buffers);
    displayedRows = rows.sort((a, b) => Number(a[5] === draftedStatus) - Number(b[5] === draftedStatus));
    results.hidden = rows.length === 0;
    exceptions.checked = false;
    const reused = details["Schedule month reused"];
    document.querySelector("#source").textContent = reused
      ? `Schedule reused: ${details["Schedule tab"]} (${reused}). Confirm amounts, period expiry and existing postings before importing.`
      : `Schedule tab: ${details["Schedule tab"]}. Check for existing postings before import.`;
    const drafts = details["Draft entries"];
    const review = details["Rows requiring review"];
    const summary = drafts ? `${drafts} draft entries generated` : "No eligible entries to generate";
    const missing = !details["Schedule tab"] && (reuseLatest
      ? "No dated schedule found for this month or an earlier month."
      : "No schedule found for this month. Add its schedule or enable reuse of the latest earlier schedule.");
    report(missing || `${month} · ${summary}${reused ? ` · Reused ${reused}` : ""}${review ? ` · ${review} to review` : ""}`);
    if (!rows.length) return;
    renderRows();
    downloadUrl = URL.createObjectURL(new Blob([zip], { type: "application/zip" }));
    download.href = downloadUrl;
    download.download = `Monthly_Journal_Entries_${month}.zip`;
    download.hidden = false;
  } catch (error) {
    report(error.message, true);
  } finally {
    controls.forEach(control => { control.disabled = false; });
    runButton.textContent = "Generate entries";
    running = false;
  }
});

document.getElementById('open-sop').addEventListener('click', () => document.getElementById('sop').showModal())
document.getElementById('close-sop').addEventListener('click', () => document.getElementById('sop').close())
