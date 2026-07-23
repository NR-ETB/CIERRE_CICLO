const loading = document.querySelector("#loading-summary");
const content = document.querySelector("#summary-content");
const errorBox = document.querySelector("#summary-error");
const numberFormat = new Intl.NumberFormat("es-CO");

const params = new URLSearchParams(window.location.search);
const jobId = params.get("job");

function fail(message) {
  loading.hidden = true;
  content.hidden = true;
  errorBox.textContent = message;
  errorBox.hidden = false;
}

function formatDateTime(value) {
  if (!value) return "—";
  const [date, time = ""] = String(value).split(" ");
  return time ? `${date} · ${time.slice(0, 5)}` : date;
}

function render(job) {
  const summary = job.summary;
  const isRetention = summary.source_kind === "retentions";
  document.querySelector("#summary-subtitle").textContent = `${summary.source_file} · ${numberFormat.format(summary.segmented_rows)} registros incluidos en el resultado.`;
  document.querySelector("#download-button").href = job.download_url;
  document.querySelector("#processed-count").textContent = numberFormat.format(summary.processed_rows);
  document.querySelector("#segmented-count").textContent = numberFormat.format(summary.segmented_rows);
  document.querySelector("#eligible-count").textContent = numberFormat.format(isRetention ? summary.retention_matches : summary.pending_eligible);
  document.querySelector("#eligible-label").textContent = isRetention ? "Retenciones del D-1" : "Pendientes que cumplen 1 día";
  document.querySelector("#eligible-note").textContent = isRetention ? `Fecha objetivo: ${summary.retention_target_date}` : `Día operativo: ${summary.order_target_date}`;
  document.querySelector("#cutoff-chip").textContent = isRetention ? `Corte: ${formatDateTime(summary.cutoff)}` : `Órdenes: ${summary.order_target_date}`;
  document.querySelector("#source-file").textContent = summary.source_file;
  document.querySelector("#source-type").textContent = summary.source_sheet ? `${summary.source_type} · ${summary.source_sheet}` : summary.source_type;
  document.querySelector("#ignored-count").textContent = numberFormat.format(summary.ignored_rows);
  document.querySelector("#invalid-date-count").textContent = numberFormat.format(isRetention ? summary.invalid_retention_dates : summary.invalid_order_dates);
  document.querySelector("#invalid-date-label").textContent = isRetention ? "Fechas de retención inválidas" : "Fechas operativas inválidas";
  const contentHash = String(summary.row_content_sha256 || "");
  document.querySelector("#content-hash").textContent = contentHash ? `${contentHash.slice(0, 16)}…` : "No disponible";

  const body = document.querySelector("#segment-table-body");
  body.replaceChildren();
  summary.rules.forEach((rule) => {
    const row = document.createElement("tr");
    const segmentCell = document.createElement("td");
    const countCell = document.createElement("td");
    const ruleCell = document.createElement("td");
    segmentCell.textContent = rule.segment;
    countCell.textContent = numberFormat.format(summary.segment_counts[rule.segment] || 0);
    ruleCell.textContent = `${rule.description} · ${rule.states}`;
    row.append(segmentCell, countCell, ruleCell);
    body.append(row);
  });

  const warnings = document.querySelector("#warnings-list");
  warnings.replaceChildren();
  const messages = summary.warnings.length ? summary.warnings : ["No se detectaron inconsistencias en los datos segmentados."];
  messages.forEach((message, index) => {
    const notice = document.createElement("div");
    notice.className = `notice${summary.warnings.length ? " warning" : ""}`;
    notice.textContent = message;
    warnings.append(notice);
  });

  loading.hidden = true;
  content.hidden = false;
}

async function loadSummary() {
  if (!jobId) return fail("No se indicó el proceso que deseas consultar.");
  try {
    const response = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, { cache: "no-store" });
    const job = await response.json();
    if (!response.ok) throw new Error(job.error || "No se encontró el proceso.");
    if (job.status === "failed") throw new Error(job.error || "El procesamiento falló.");
    if (job.status !== "completed") {
      window.location.replace("/");
      return;
    }
    render(job);
  } catch (error) {
    fail(error.message);
  }
}

loadSummary();
