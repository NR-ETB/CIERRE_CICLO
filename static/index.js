const form = document.querySelector("#upload-form");
const fileInput = document.querySelector("#file-input");
const rfFileInput = document.querySelector("#rf-file-input");
const cutoffInput = document.querySelector("#cutoff-input");
const dropZone = document.querySelector("#drop-zone");
const filePill = document.querySelector("#file-pill");
const rfDropZone = document.querySelector("#rf-drop-zone");
const rfFilePill = document.querySelector("#rf-file-pill");
const rfDropTitle = document.querySelector("#rf-drop-title");
const rfDropSubtitle = document.querySelector("#rf-drop-subtitle");
const dropTitle = document.querySelector("#drop-title");
const dropSubtitle = document.querySelector("#drop-subtitle");
const submitButton = document.querySelector("#submit-button");
const progressPanel = document.querySelector("#progress-panel");
const progressMessage = document.querySelector("#progress-message");
const progressPercent = document.querySelector("#progress-percent");
const progressBar = document.querySelector("#progress-bar");
const progressDetail = document.querySelector("#progress-detail");
const errorBox = document.querySelector("#error-box");

let selectedFile = null;
let selectedRfFile = null;
let pollTimer = null;

function localDateTimeValue(date) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

cutoffInput.value = localDateTimeValue(new Date());

function formatSize(bytes) {
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function showError(message) {
  errorBox.textContent = message;
  errorBox.hidden = false;
  progressPanel.hidden = true;
  submitButton.disabled = !selectedFile;
}

function setProgress(percent, message, detail = "No cierres esta página mientras termina el proceso.") {
  const safePercent = Math.max(0, Math.min(100, Number(percent) || 0));
  progressPanel.hidden = false;
  progressBar.style.width = `${safePercent}%`;
  progressPercent.textContent = `${Math.round(safePercent)}%`;
  progressMessage.textContent = message;
  progressDetail.textContent = detail;
}

function useFile(file, kind = "primary") {
  if (!file) return;
  const isRf = kind === "rf";
  const extension = file.name.split(".").pop().toLowerCase();
  if (!["csv", "xlsx"].includes(extension)) {
    if (isRf) selectedRfFile = null;
    else selectedFile = null;
    submitButton.disabled = !selectedFile;
    showError("Selecciona un archivo con extensión CSV o XLSX.");
    return;
  }
  if (file.size > 2 * 1024 * 1024 * 1024) {
    if (isRf) selectedRfFile = null;
    else selectedFile = null;
    submitButton.disabled = !selectedFile;
    showError("El archivo supera el límite local de 2 GB.");
    return;
  }
  if (isRf) {
    selectedRfFile = file;
    rfFilePill.textContent = `${file.name} · ${formatSize(file.size)}`;
    rfFilePill.hidden = false;
    rfDropTitle.textContent = "Base RF lista para el cruce";
    rfDropSubtitle.textContent = "Puedes hacer clic para reemplazarla";
  } else {
    selectedFile = file;
    filePill.textContent = `${file.name} · ${formatSize(file.size)}`;
    filePill.hidden = false;
    dropTitle.textContent = "Base principal lista";
    dropSubtitle.textContent = "Puedes hacer clic para reemplazarla";
  }
  errorBox.hidden = true;
  submitButton.disabled = !selectedFile;
}

fileInput.addEventListener("change", () => useFile(fileInput.files[0], "primary"));
rfFileInput.addEventListener("change", () => useFile(rfFileInput.files[0], "rf"));

function configureDropZone(zone, kind) {
  ["dragenter", "dragover"].forEach((eventName) => {
    zone.addEventListener(eventName, (event) => {
      event.preventDefault();
      zone.classList.add("is-dragging");
    });
  });
  ["dragleave", "drop"].forEach((eventName) => {
    zone.addEventListener(eventName, (event) => {
      event.preventDefault();
      zone.classList.remove("is-dragging");
    });
  });
  zone.addEventListener("drop", (event) => useFile(event.dataTransfer.files[0], kind));
}

configureDropZone(dropZone, "primary");
configureDropZone(rfDropZone, "rf");

async function pollJob(jobId) {
  try {
    const response = await fetch(`/api/jobs/${jobId}`, { cache: "no-store" });
    const job = await response.json();
    if (!response.ok) throw new Error(job.error || "No fue posible consultar el proceso.");
    const rows = job.processed_rows ? Number(job.processed_rows).toLocaleString("es-CO") : "0";
    const detail = job.status === "processing" ? `${rows} registros revisados.` : "No cierres esta página mientras termina el proceso.";
    setProgress(job.percent || 0, job.message || "Procesando…", detail);
    if (job.status === "completed") {
      window.location.assign(`/resumen.html?job=${encodeURIComponent(jobId)}`);
      return;
    }
    if (job.status === "failed") throw new Error(job.error || job.message || "El procesamiento falló.");
    pollTimer = window.setTimeout(() => pollJob(jobId), 900);
  } catch (error) {
    showError(error.message);
  }
}

form.addEventListener("submit", (event) => {
  event.preventDefault();
  if (!selectedFile) return showError("Selecciona la base antes de continuar.");
  if (!cutoffInput.value) return showError("Indica la fecha de ejecución o corte.");

  if (pollTimer) window.clearTimeout(pollTimer);
  errorBox.hidden = true;
  submitButton.disabled = true;
  const uploadLabel = selectedRfFile ? "Subiendo las bases…" : "Subiendo la base…";
  setProgress(0, uploadLabel, "La velocidad depende del tamaño de los archivos.");

  const request = new XMLHttpRequest();
  request.open("POST", "/api/jobs");
  request.setRequestHeader("Content-Type", "application/octet-stream");
  request.setRequestHeader("X-Filename", encodeURIComponent(selectedFile.name));
  request.setRequestHeader("X-Primary-Size", String(selectedFile.size));
  if (selectedRfFile) request.setRequestHeader("X-RF-Filename", encodeURIComponent(selectedRfFile.name));
  request.setRequestHeader("X-Cutoff", cutoffInput.value);

  request.upload.addEventListener("progress", (progressEvent) => {
    if (!progressEvent.lengthComputable) return;
    const uploadPercent = (progressEvent.loaded / progressEvent.total) * 100;
    setProgress(uploadPercent, uploadLabel, `${formatSize(progressEvent.loaded)} de ${formatSize(progressEvent.total)}`);
  });

  request.addEventListener("load", () => {
    let payload = {};
    try { payload = JSON.parse(request.responseText || "{}"); } catch { payload = {}; }
    if (request.status !== 202 || !payload.job_id) {
      showError(payload.error || "No fue posible iniciar el procesamiento.");
      return;
    }
    setProgress(2, "Archivo recibido. Preparando la base…");
    pollJob(payload.job_id);
  });

  request.addEventListener("error", () => showError("Se perdió la conexión con la aplicación local."));
  request.send(selectedRfFile ? new Blob([selectedFile, selectedRfFile]) : selectedFile);
});
