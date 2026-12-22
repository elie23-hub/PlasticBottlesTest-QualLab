const statusLine = document.getElementById("statusLine");
const summaryCards = document.getElementById("summaryCards");
const panelCards = document.getElementById("panelCards");
const quotaTabs = document.getElementById("quotaTabs");
const quotaBoard = document.getElementById("quotaBoard");
const errorBox = document.getElementById("errorBox");
const refreshBtn = document.getElementById("refreshBtn");
const exportBtn = document.getElementById("exportBtn");

let latest = null;
let activeTab = "ALL";

function fmtTime(iso) {
  if (!iso) return "—";
  return new Date(iso).toLocaleString();
}

function setBusy(busy) {
  refreshBtn.disabled = busy;
  exportBtn.disabled = busy || !latest;
  refreshBtn.textContent = busy ? "Refreshing…" : "Refresh from Kobo";
}

function renderCard(label, value, sub, pct) {
  const bar = pct == null ? "" : `<div class="bar" aria-hidden="true"><span style="width:${Math.min(pct, 100)}%"></span></div>`;
  return `
    <article class="card">
      <p class="label">${label}</p>
      <p class="value">${value}</p>
      ${sub ? `<p class="sub">${sub}</p>` : ""}
      ${bar}
    </article>`;
}

function renderSummary(data) {
  summaryCards.innerHTML = [
    renderCard("Completed interviews", `${data.completed} / ${data.target_total}`, `${data.pct_of_target}% of target`, data.pct_of_target),
    renderCard("Remaining", data.remaining, "To reach 80"),
    renderCard("All submissions", data.submissions, "Includes screener stops"),
    renderCard("Terminated", data.terminated, "Did not finish the test"),
  ].join("");

  panelCards.innerHTML = data.panels
    .map((panel) =>
      renderCard(
        `${panel.label} · ${panel.completed} / ${panel.target}`,
        panel.completed,
        `${panel.order}<br>${panel.pct_of_target}% of 20 · ${panel.terminated} terminated`,
        panel.pct_of_target
      )
    )
    .join("");
}

function quotaSource(data) {
  if (activeTab === "ALL") {
    return {
      title: "All panels",
      subtitle: `${data.completed} completed interviews`,
      quotas: data.quotas_total,
    };
  }
  const panel = data.panels.find((item) => item.key === activeTab);
  return {
    title: panel.label,
    subtitle: `${panel.order} · ${panel.completed} completed`,
    quotas: panel.quotas,
  };
}

function renderQuota(quota) {
  const baseLabel = quota.base === "answered" ? `${quota.answered} Nova answers` : `${quota.base_n} completed`;
  const rows = quota.options
    .map((option) => {
      const target = option.target_n == null
        ? `${option.target_pct}%`
        : `${option.target_n} · ${option.target_pct}%`;
      return `
        <tr>
          <td>${option.label}</td>
          <td class="count">${option.count}</td>
          <td class="pct">${option.pct}%</td>
          <td class="target">${target}</td>
          <td><div class="mini-bar" aria-hidden="true"><span style="width:${Math.min(option.pct, 100)}%"></span></div></td>
        </tr>`;
    })
    .join("");
  return `
    <article class="quota-card">
      <div class="quota-banner">
        <div>
          <h3>${quota.label}</h3>
          <p>${baseLabel}</p>
        </div>
      </div>
      <div class="quota-table-wrap">
      <table class="quota-table">
        <thead>
          <tr>
            <th>Quota</th>
            <th>Count</th>
            <th>Percent</th>
            <th>Target</th>
            <th>Share</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
      </div>
    </article>`;
}

function renderQuotas(data) {
  const tabs = [{ key: "ALL", label: "All panels" }, ...data.panels.map((panel) => ({ key: panel.key, label: panel.label }))];
  quotaTabs.innerHTML = tabs
    .map((tab) => `<button type="button" data-tab="${tab.key}" class="${tab.key === activeTab ? "active" : ""}">${tab.label}</button>`)
    .join("");
  quotaTabs.querySelectorAll("button").forEach((btn) => {
    btn.addEventListener("click", () => {
      activeTab = btn.dataset.tab;
      renderQuotas(latest);
    });
  });
  const source = quotaSource(data);
  quotaBoard.innerHTML = source.quotas.map(renderQuota).join("");
}

function render(data) {
  latest = data;
  statusLine.textContent = `${data.source} · ${data.completed} completed · Updated ${fmtTime(data.generated_at)}`;
  renderSummary(data);
  renderQuotas(data);
  errorBox.hidden = true;
  exportBtn.disabled = false;
}

function showError(message) {
  errorBox.hidden = false;
  errorBox.textContent = message;
}

async function refresh() {
  setBusy(true);
  try {
    const res = await fetch("/api/stats", { cache: "no-store" });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      throw new Error(data.error || `Request failed (${res.status})`);
    }
    render(data);
  } catch (err) {
    showError(err.message || String(err));
    statusLine.textContent = "Could not refresh from Kobo.";
  } finally {
    setBusy(false);
  }
}

function exportCsv() {
  if (!latest) return;
  const lines = [["scope", "question", "option", "count", "percent", "target_n", "target_pct"]];
  const scopes = [
    { name: "All panels", quotas: latest.quotas_total },
    ...latest.panels.map((panel) => ({ name: panel.label, quotas: panel.quotas })),
  ];
  for (const scope of scopes) {
    for (const quota of scope.quotas) {
      for (const option of quota.options) {
        lines.push([
          scope.name,
          quota.key,
          `"${option.label.replaceAll('"', '""')}"`,
          option.count,
          option.pct,
          option.target_n == null ? "" : option.target_n,
          option.target_pct,
        ]);
      }
    }
  }
  const csv = lines.map((row) => row.join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "plastic_bottles_progress.csv";
  a.click();
  URL.revokeObjectURL(url);
}

refreshBtn.addEventListener("click", refresh);
exportBtn.addEventListener("click", exportCsv);
refresh();
setInterval(refresh, 60000);
