"use strict";

const { clean, fold, countBy, readFile, graphRowsFromRecords } = window.JnlDashboardData;
const GRAPH_TRANSFER_KEY = "jnl-2027-graph-data";
const COLORS = ["#3478c8", "#c49336", "#23856f", "#8062bc", "#e17b5d", "#55a4a0", "#ce6682", "#7186a4"];
const charts = {};
let records = [];

const $ = selector => document.querySelector(selector);

function activeFilters() {
  return {
    diocese: $("#filter-diocese").value,
    status: $("#filter-status").value,
    sex: $("#filter-sex").value,
    veteran: $("#filter-veteran").value
  };
}

function filteredRecords() {
  const filters = activeFilters();
  return records.filter(row =>
    (!filters.diocese || row.diocese === filters.diocese) &&
    (!filters.status || row.status === filters.status) &&
    (!filters.sex || row.sex === filters.sex) &&
    (!filters.veteran || row.veteran === (filters.veteran === "veterano"))
  );
}

function fillOptions(selector, values) {
  const select = $(selector);
  while (select.options.length > 1) select.remove(1);
  for (const value of values) {
    if (!value) continue;
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.append(option);
  }
}

function populateFilters() {
  fillOptions("#filter-diocese", [...new Set(records.map(row => row.diocese))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  fillOptions("#filter-status", [...new Set(records.map(row => row.status).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  fillOptions("#filter-sex", [...new Set(records.map(row => row.sex).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
}

function applyFilters(filters = {}) {
  for (const [key, selector] of Object.entries({
    diocese: "#filter-diocese",
    status: "#filter-status",
    sex: "#filter-sex",
    veteran: "#filter-veteran"
  })) {
    const select = $(selector);
    if ([...select.options].some(option => option.value === filters[key])) select.value = filters[key];
  }
}

function saveTransferState() {
  try {
    sessionStorage.setItem(GRAPH_TRANSFER_KEY, JSON.stringify({
      version: 1,
      records,
      filters: activeFilters()
    }));
    return true;
  } catch {
    $("#graphics-status").textContent = "Não foi possível guardar os dados resumidos nesta sessão.";
    $("#graphics-status").classList.add("error");
    return false;
  }
}

function makeBar(id, entries, horizontal = true, clickable = false) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "bar",
    data: {
      labels,
      datasets: [{
        data: entries.map(([, count]) => count),
        backgroundColor: labels.map((_, index) => COLORS[index % COLORS.length]),
        borderRadius: 5,
        maxBarThickness: 25
      }]
    },
    options: {
      indexAxis: horizontal ? "y" : "x",
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { right: horizontal ? 20 : 2, top: horizontal ? 2 : 16 } },
      plugins: {
        legend: { display: false },
        datalabels: {
          display: context => Number(context.dataset.data[context.dataIndex]) > 0,
          color: "#64748a",
          formatter: value => value,
          anchor: "end",
          align: horizontal ? "end" : "top",
          clamp: true,
          clip: false,
          font: { family: "DM Sans", size: 9, weight: "700" }
        },
        tooltip: {
          backgroundColor: "#102544",
          padding: 9,
          callbacks: { label: context => ` ${context.parsed[horizontal ? "x" : "y"]} inscritos` }
        }
      },
      scales: {
        x: { beginAtZero: true, grid: { color: "#edf1f5", drawBorder: false }, ticks: { color: "#8290a1", precision: 0, font: { size: 9 } } },
        y: { grid: { display: false, drawBorder: false }, ticks: { color: "#64748a", font: { size: 9 } } }
      },
      onClick: clickable ? (_event, elements) => {
        if (!elements.length) return;
        const selected = labels[elements[0].index];
        $("#filter-diocese").value = $("#filter-diocese").value === selected ? "" : selected;
        renderCharts();
        saveTransferState();
      } : undefined,
      onHover: clickable ? (event, elements) => { event.native.target.style.cursor = elements.length ? "pointer" : "default"; } : undefined
    }
  });
}

function makeDoughnut(id, entries, letterChart = false) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "doughnut",
    data: {
      labels,
      datasets: [{
        data: entries.map(([, count]) => count),
        backgroundColor: letterChart ? ["#23856f", "#e4a344", "#8062bc"] : labels.map((_, index) => COLORS[index % COLORS.length]),
        borderColor: "#fff",
        borderWidth: 3,
        hoverOffset: 5
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "67%",
      plugins: {
        datalabels: {
          display: context => {
            const values = context.dataset.data;
            const total = values.reduce((sum, value) => sum + Number(value || 0), 0);
            return total > 0 && Number(values[context.dataIndex]) > 0;
          },
          formatter: (value, context) => {
            const total = context.dataset.data.reduce((sum, item) => sum + Number(item || 0), 0);
            return total ? `${Math.round(Number(value) / total * 100)}%` : "";
          },
          color: "#fff",
          font: { family: "DM Sans", size: 10, weight: "700" }
        },
        legend: {
          position: "right",
          labels: { color: "#64748a", boxWidth: 9, boxHeight: 9, padding: 11, font: { size: 9 }, usePointStyle: true, pointStyle: "circle" }
        },
        tooltip: {
          callbacks: {
            label: context => {
              const total = context.dataset.data.reduce((sum, value) => sum + Number(value || 0), 0);
              const eligible = letterChart ? total - Number(context.dataset.data[2] || 0) : total;
              if (letterChart && context.label === "Coordenador") {
                const percent = total ? Math.round(context.parsed / total * 100) : 0;
                return ` Coordenador: ${context.parsed} (${percent}% do total; isento, fora do cálculo de pendências)`;
              }
              const denominator = letterChart ? eligible : total;
              const percent = denominator ? Math.round(context.parsed / denominator * 100) : 0;
              return ` ${context.label}: ${context.parsed} (${percent}%${letterChart ? " dos elegíveis" : ""})`;
            }
          }
        }
      }
    }
  });
}

function renderCharts() {
  const rows = filteredRecords();
  const dioceses = countBy(rows, row => row.diocese).sort((a, b) => a[0].localeCompare(b[0], "pt-BR"));
  makeBar("chart-diocese", dioceses.length ? dioceses : [["Nenhuma diocese", 0]], true, true);
  const ministries = countBy(rows, row => row.ministries);
  makeBar("chart-ministries", ministries.length ? ministries : [["Nenhum informado", 0]]);
  const ageOrder = ["<18", "18-21", "22-25", "26-30", "30+"];
  const ages = new Map(countBy(rows, row => row.ageBand));
  makeDoughnut("chart-age", ageOrder.map(label => [label, ages.get(label) || 0]));
  makeDoughnut("chart-sex", countBy(rows, row => row.sex));
  makeDoughnut("chart-letters", [
    ["Entregue", rows.filter(row => row.letterStatus === "delivered").length],
    ["Pendente", rows.filter(row => row.letterStatus === "pending").length],
    ["Coordenador", rows.filter(row => row.letterStatus === "coordinator").length]
  ], true);

  const basicOrder = ["Sim", "Não, estou fazendo", "Não, não iniciei"];
  const basicCounts = new Map(countBy(rows, row => {
    const answer = fold(row.basic);
    if (answer === "sim") return "Sim";
    if (answer.startsWith("nao, estou fazendo") || answer.startsWith("nao estou fazendo")) return "Não, estou fazendo";
    if (answer.startsWith("nao, nao iniciei") || answer.startsWith("nao nao iniciei")) return "Não, não iniciei";
    return clean(row.basic) || "Não informado";
  }));
  const basic = basicOrder.map(label => [label, basicCounts.get(label) || 0]);
  for (const entry of basicCounts) if (!basicOrder.includes(entry[0])) basic.push(entry);
  makeBar("chart-basic", basic);
  const querigmatic = countBy(rows, row => row.querigmatic);
  makeBar("chart-querigmatico", querigmatic.length ? querigmatic : [["Nenhuma etapa informada", 0]]);
  const sacraments = countBy(rows, row => row.sacraments);
  makeBar("chart-sacraments", sacraments.length ? sacraments : [["Nenhum informado", 0]]);
  makeBar("chart-marital", countBy(rows, row => row.marital));
  makeDoughnut("chart-experience", [
    ["Estreantes", rows.filter(row => !row.veteran).length],
    ["Já participou", rows.filter(row => row.veteran).length]
  ]);
}

function activateGraphData(data, statusText, filters = {}) {
  if (!Array.isArray(data) || data.length === 0) throw new Error("Não há dados de inscrição válidos para os gráficos.");
  records = data;
  populateFilters();
  applyFilters(filters);
  $("#graphics-content").hidden = false;
  $("#graphics-status").classList.remove("error");
  $("#graphics-status").textContent = statusText;
  renderCharts();
  saveTransferState();
}

async function loadFile(file) {
  const status = $("#graphics-status");
  status.classList.remove("error");
  status.textContent = "Lendo a planilha localmente…";
  try {
    const registrants = await readFile(file);
    activateGraphData(
      graphRowsFromRecords(registrants),
      `${file.name} · ${registrants.length} inscrições · visualização resumida neste navegador.`
    );
  } catch (error) {
    status.textContent = error instanceof Error ? error.message : "Não foi possível processar a planilha.";
    status.classList.add("error");
  }
}

function loadStoredData() {
  try {
    const stored = sessionStorage.getItem(GRAPH_TRANSFER_KEY);
    if (!stored) return false;
    const state = JSON.parse(stored);
    if (state.version !== 1 || !Array.isArray(state.records)) throw new Error("Os dados compartilhados estão inválidos. Carregue a planilha novamente.");
    activateGraphData(state.records, `${state.records.length} inscrições · dados resumidos recebidos do painel.`, state.filters);
    return true;
  } catch (error) {
    $("#graphics-status").textContent = error instanceof Error ? error.message : "Não foi possível recuperar os dados compartilhados.";
    $("#graphics-status").classList.add("error");
    return false;
  }
}

$("#graphics-file").addEventListener("change", event => {
  const input = event.target;
  const file = input.files && input.files[0];
  input.value = "";
  if (file) loadFile(file);
});
["#filter-diocese", "#filter-status", "#filter-sex", "#filter-veteran"].forEach(selector => {
  $(selector).addEventListener("change", () => {
    renderCharts();
    saveTransferState();
  });
});
$("#clear-graphics-filters").addEventListener("click", () => {
  $("#filter-diocese").value = "";
  $("#filter-status").value = "";
  $("#filter-sex").value = "";
  $("#filter-veteran").value = "";
  renderCharts();
  saveTransferState();
});

if (window.Chart && window.ChartDataLabels) {
  Chart.register(ChartDataLabels);
  loadStoredData();
} else {
  $("#graphics-status").textContent = "Não foi possível carregar Chart.js e chartjs-plugin-datalabels.";
  $("#graphics-status").classList.add("error");
}
