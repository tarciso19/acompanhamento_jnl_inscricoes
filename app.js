"use strict";

const AGE_REFERENCE = new Date(2027, 0, 15);
const FIELD = {
  name: "Nome",
  registrationCode: "Código da inscrição",
  status: "Status",
  cancelled: "Cancelada?",
  birthDate: "Data de Nascimento",
  sex: "Sexo",
  diocese: "Qual a sua Arqui/Diocese?",
  city: "Cidade",
  ministry: "Possui Ministério de Serviço?",
  querigmatic: "Quais etapas do Módulo Querigmático você já concluiu?",
  basic: "Você já concluiu o módulo básico?",
  marital: "Estado Civil",
  sacraments: "Quais sacramentos você possui?",
  veteran: "Já participou de alguma edição do Jesus no Litoral?",
  medication: "Se fizer uso de MEDICAÇÃO CONTÍNUA insira aqui. Caso não faça, deixe em branco",
  diagnosis: "Possui algum diagnóstico médico? Se SIM, informe qual. Se NÃO, deixe EM BRANCO",
  allergy: "Se possuir ALERGIA insira aqui. Caso não possua, deixe em branco",
  restriction: "Possui alguma restrição alimentar? Se SIM, informe qual. Se NÃO, deixe EM BRANCO",
  psychological: "Faz acompanhamento psicológico?",
  psychiatric: "Faz acompanhamento psiquiátrico?",
  letter: "Carta de Envio",
  drive: "Link Pasta Drive"
};
const HEALTH_FIELDS = [[FIELD.medication, "Medicação"], [FIELD.diagnosis, "Diagnóstico"], [FIELD.allergy, "Alergia"], [FIELD.restriction, "Restrição alimentar"]];
const COLORS = ["#3478c8", "#c49336", "#23856f", "#8062bc", "#e17b5d", "#55a4a0", "#ce6682", "#7186a4"];
const charts = {};
let registrants = [];

const $ = selector => document.querySelector(selector);
const clean = value => String(value ?? "").trim();
const fold = value => clean(value).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLocaleLowerCase("pt-BR");
const normalizedHeader = value => fold(value).replace(/[^a-z0-9]/g, "");
const isEmptyAnswer = value => ["", "nao", ".", "-"].includes(fold(value));
const isYes = value => ["sim", "yes"].includes(fold(value));

const barValueLabels = {
  id: "barValueLabels",
  afterDatasetsDraw(chart) {
    if (chart.config.type !== "bar") return;
    const horizontal = chart.options.indexAxis === "y";
    const dataset = chart.data.datasets[0];
    const metadata = chart.getDatasetMeta(0);
    const { ctx, chartArea } = chart;
    ctx.save();
    ctx.font = "600 10px DM Sans, sans-serif";
    ctx.textBaseline = "middle";
    dataset.data.forEach((value, index) => {
      const { x, y } = metadata.data[index].getProps(["x", "y"], true);
      ctx.fillStyle = "#64748a";
      if (horizontal) {
        const labelX = value ? Math.max(chartArea.left + 12, x - 5) : chartArea.left + 5;
        ctx.textAlign = value ? "right" : "left";
        ctx.fillText(String(value), labelX, y);
      } else {
        ctx.textAlign = "center";
        ctx.fillText(String(value), x, Math.max(chartArea.top + 6, y - 9));
      }
    });
    ctx.restore();
  }
};

const doughnutPercentLabels = {
  id: "doughnutPercentLabels",
  afterDatasetsDraw(chart) {
    const dataset = chart.data.datasets[0];
    const metadata = chart.getDatasetMeta(0);
    const total = dataset.data.reduce((sum, value) => sum + Number(value || 0), 0);
    if (!total) return;
    const { ctx } = chart;
    ctx.save();
    ctx.fillStyle = "#fff";
    ctx.font = "700 10px DM Sans, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    metadata.data.forEach((arc, index) => {
      const value = Number(dataset.data[index] || 0);
      const percentage = Math.round(value / total * 100);
      if (!value || percentage < 8) return;
      const props = arc.getProps(["startAngle", "endAngle", "innerRadius", "outerRadius", "x", "y"], true);
      const angle = (props.startAngle + props.endAngle) / 2;
      const radius = (props.innerRadius + props.outerRadius) / 2;
      ctx.fillText(`${percentage}%`, props.x + Math.cos(angle) * radius, props.y + Math.sin(angle) * radius);
    });
    ctx.restore();
  }
};

function titleCaseCity(value) {
  const smallWords = new Set(["da", "das", "de", "do", "dos", "e"]);
  return clean(value).toLocaleLowerCase("pt-BR").split(/(\s+|-)/).map((part, index, parts) => {
    if (/^\s+$|^-$/u.test(part)) return part;
    const wordIndex = parts.slice(0, index).filter(entry => !/^\s+$|^-$/u.test(entry)).length;
    if (wordIndex && smallWords.has(part)) return part;
    return part.replace(/^([a-záàâãéêíóôõúüç])/u, letter => letter.toLocaleUpperCase("pt-BR"));
  }).join("");
}

function ageAtReference(value) {
  const match = clean(value).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;
  const day = Number(match[1]), month = Number(match[2]) - 1, year = Number(match[3]);
  const birth = new Date(year, month, day);
  if (birth.getFullYear() !== year || birth.getMonth() !== month || birth.getDate() !== day || birth > AGE_REFERENCE) return null;
  return AGE_REFERENCE.getFullYear() - year - (AGE_REFERENCE.getMonth() < month || (AGE_REFERENCE.getMonth() === month && AGE_REFERENCE.getDate() < day) ? 1 : 0);
}

function ageBand(age) {
  if (age === null) return "Não informada";
  if (age < 18) return "<18";
  if (age <= 21) return "18-21";
  if (age <= 25) return "22-25";
  if (age <= 30) return "26-30";
  return "30+";
}

function splitValues(value) {
  return clean(value).split(",").map(item => item.trim()).filter(Boolean);
}

function excelCellText(value, field) {
  if (value instanceof Date) {
    if (field === FIELD.birthDate) {
      return `${String(value.getUTCDate()).padStart(2, "0")}/${String(value.getUTCMonth() + 1).padStart(2, "0")}/${value.getUTCFullYear()}`;
    }
    return value.toLocaleString("pt-BR");
  }
  if (field === FIELD.birthDate && typeof value === "number") {
    const date = window.XLSX.SSF.parse_date_code(value);
    if (date) return `${String(date.d).padStart(2, "0")}/${String(date.m).padStart(2, "0")}/${date.y}`;
  }
  return value == null ? "" : String(value).trim();
}

function normalizeRecord(raw) {
  const row = {};
  for (const [heading, value] of Object.entries(raw)) {
    const field = heading.replace(/^\uFEFF/, "").trim();
    row[field] = excelCellText(value, field);
  }
  row[FIELD.diocese] = clean(row[FIELD.diocese]).replace(/^\s*\d+\.\s*/, "").trim() || "Não informada";
  row[FIELD.city] = titleCaseCity(row[FIELD.city]);
  for (const [field] of HEALTH_FIELDS) if (isEmptyAnswer(row[field])) row[field] = "";
  row._age = ageAtReference(row[FIELD.birthDate]);
  row._ageBand = ageBand(row._age);
  row._ministries = splitValues(row[FIELD.ministry]);
  row._querigmatic = splitValues(row[FIELD.querigmatic]);
  row._sacraments = splitValues(row[FIELD.sacraments]);
  row._veteran = isYes(row[FIELD.veteran]);
  row._healthAlert = Boolean(row[FIELD.medication] || isYes(row[FIELD.psychological]) || isYes(row[FIELD.psychiatric]));
  row._minor = row._age !== null && row._age < 18;
  row._healthBadges = HEALTH_FIELDS.filter(([field]) => Boolean(row[field])).map(([, label]) => label);
  if (isYes(row[FIELD.psychological])) row._healthBadges.push("Acomp. psicológico");
  if (isYes(row[FIELD.psychiatric])) row._healthBadges.push("Acomp. psiquiátrico");
  row._letterStatus = letterStatus(row[FIELD.letter]);
  row._letterDelivered = row._letterStatus === "delivered";
  row._letterCoordinator = row._letterStatus === "coordinator";
  row._driveLink = clean(row[FIELD.drive]);
  return row;
}

function letterStatus(value) {
  const normalized = fold(value);
  if (normalized.includes("coord")) return "coordinator";
  if (["sim", "entregue", "true", "ok", "x"].includes(normalized)) return "delivered";
  return "pending";
}

function countBy(rows, getValues) {
  const counts = new Map();
  for (const row of rows) {
    const values = getValues(row);
    for (const value of (Array.isArray(values) ? values : [values])) {
      const label = clean(value) || "Não informado";
      counts.set(label, (counts.get(label) || 0) + 1);
    }
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], "pt-BR"));
}

function filteredRows() {
  const diocese = $("#filter-diocese").value;
  const status = $("#filter-status").value;
  const sex = $("#filter-sex").value;
  const veteran = $("#filter-veteran").value;
  return registrants.filter(row => (!diocese || row[FIELD.diocese] === diocese) &&
    (!status || row[FIELD.status] === status) &&
    (!sex || row[FIELD.sex] === sex) &&
    (!veteran || row._veteran === (veteran === "veterano")));
}

function setKpis(rows) {
  const ok = rows.filter(row => fold(row[FIELD.status]) === "ok").length;
  const pending = rows.filter(row => fold(row[FIELD.status]) === "pendente").length;
  const dioceses = new Set(rows.map(row => row[FIELD.diocese]).filter(value => value && value !== "Não informada"));
  const ages = rows.map(row => row._age).filter(age => age !== null);
  const veterans = rows.filter(row => row._veteran).length;
  const lettersDelivered = rows.filter(row => row._letterStatus === "delivered").length;
  const lettersPending = rows.filter(row => row._letterStatus === "pending").length;
  const lettersCoordinators = rows.filter(row => row._letterStatus === "coordinator").length;
  const eligibleForLetter = lettersDelivered + lettersPending;
  $("#kpi-total").textContent = rows.length.toLocaleString("pt-BR");
  $("#kpi-ok").textContent = ok.toLocaleString("pt-BR");
  $("#kpi-pending").textContent = pending.toLocaleString("pt-BR");
  $("#kpi-dioceses").textContent = String(dioceses.size);
  $("#kpi-age").innerHTML = `${ages.length ? (ages.reduce((sum, age) => sum + age, 0) / ages.length).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) : "—"}<small> anos</small>`;
  $("#kpi-health").textContent = String(rows.filter(row => row._healthAlert).length);
  $("#kpi-veterans").innerHTML = `${rows.length ? Math.round(veterans / rows.length * 100) : 0}<small>%</small>`;
  $("#kpi-veteran-count").textContent = String(veterans);
  $("#kpi-letter-percent").innerHTML = `${eligibleForLetter ? Math.round(lettersDelivered / eligibleForLetter * 100) : 0}<small>%</small>`;
  $("#kpi-letter-count").textContent = String(lettersDelivered);
  $("#kpi-letter-pending").textContent = String(lettersPending);
  $("#kpi-letter-coordinators").textContent = String(lettersCoordinators);
}

function makeBar(id, entries, horizontal = false, clickable = false) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "bar",
    data: { labels, datasets: [{ data: entries.map(([, count]) => count), backgroundColor: labels.map((_, i) => COLORS[i % COLORS.length]), borderRadius: 5, maxBarThickness: 25 }] },
    plugins: [barValueLabels],
    options: {
      indexAxis: horizontal ? "y" : "x", responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false }, tooltip: { backgroundColor: "#102544", padding: 9, callbacks: { label: context => ` ${context.parsed[horizontal ? "x" : "y"]} inscritos` } } },
      scales: {
        x: { beginAtZero: true, grid: { color: "#edf1f5", drawBorder: false }, ticks: { color: "#8290a1", precision: 0, font: { size: 9 } } },
        y: { grid: { display: false, drawBorder: false }, ticks: { color: "#64748a", font: { size: 9 } } }
      },
      onClick: clickable ? (_event, elements) => {
        if (!elements.length) return;
        const selected = labels[elements[0].index];
        $("#filter-diocese").value = $("#filter-diocese").value === selected ? "" : selected;
        renderDashboard();
      } : undefined,
      onHover: clickable ? (event, elements) => { event.native.target.style.cursor = elements.length ? "pointer" : "default"; } : undefined
    }
  });
}

function makeDoughnut(id, entries, showPercentage = false, letterChart = false) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "doughnut",
    data: { labels, datasets: [{ data: entries.map(([, count]) => count), backgroundColor: letterChart ? ["#23856f", "#e4a344", "#8062bc"] : labels.map((_, i) => COLORS[i % COLORS.length]), borderColor: "#fff", borderWidth: 3, hoverOffset: 5 }] },
    plugins: showPercentage ? [doughnutPercentLabels] : [],
    options: {
      responsive: true, maintainAspectRatio: false, cutout: "67%",
      plugins: {
        legend: { position: "right", labels: { color: "#64748a", boxWidth: 9, boxHeight: 9, padding: 11, font: { size: 9 }, usePointStyle: true, pointStyle: "circle" } },
        tooltip: { callbacks: { label: context => {
          const total = context.dataset.data.reduce((sum, value) => sum + value, 0);
          const eligible = letterChart ? total - (context.dataset.data[2] || 0) : total;
          const percentage = letterChart && context.label !== "Coordenador"
            ? eligible ? Math.round(context.parsed / eligible * 100) : 0
            : total ? Math.round(context.parsed / total * 100) : 0;
          if (letterChart && context.label === "Coordenador") {
            return ` Coordenador: ${context.parsed} (${percentage}% do total; isento, fora do cálculo de pendências)`;
          }
          if (letterChart) return ` ${context.label}: ${context.parsed} (${percentage}% dos elegíveis)`;
          return showPercentage ? ` ${context.label}: ${percentage}% (${context.parsed})` : ` ${context.label}: ${context.parsed}`;
        } } }
      }
    }
  });
}

function renderCharts(rows) {
  const dioceses = countBy(rows, row => row[FIELD.diocese]).sort((a, b) => a[0].localeCompare(b[0], "pt-BR"));
  makeBar("chart-diocese", dioceses, true, true);
  const ministries = countBy(rows, row => row._ministries);
  makeBar("chart-ministries", ministries.length ? ministries : [["Nenhum informado", 0]], true);
  const ages = new Map(countBy(rows, row => row._ageBand));
  const ageOrder = ["<18", "18-21", "22-25", "26-30", "30+"];
  makeDoughnut("chart-age", ageOrder.map(label => [label, ages.get(label) || 0]));
  makeDoughnut("chart-sex", countBy(rows, row => row[FIELD.sex]));
  makeDoughnut("chart-letters", [
    ["Entregue", rows.filter(row => row._letterStatus === "delivered").length],
    ["Pendente", rows.filter(row => row._letterStatus === "pending").length],
    ["Coordenador", rows.filter(row => row._letterStatus === "coordinator").length]
  ], true, true);

  const basicOrder = ["Sim", "Não, estou fazendo", "Não, não iniciei"];
  const basicCounts = new Map(countBy(rows, row => {
    const answer = fold(row[FIELD.basic]);
    if (answer === "sim") return "Sim";
    if (answer.startsWith("nao, estou fazendo") || answer.startsWith("nao estou fazendo")) return "Não, estou fazendo";
    if (answer.startsWith("nao, nao iniciei") || answer.startsWith("nao nao iniciei")) return "Não, não iniciei";
    return clean(row[FIELD.basic]) || "Não informado";
  }));
  const basic = basicOrder.map(label => [label, basicCounts.get(label) || 0]);
  for (const entry of basicCounts) if (!basicOrder.includes(entry[0])) basic.push(entry);
  makeBar("chart-basic", basic, true);
  const querigmatic = countBy(rows, row => row._querigmatic);
  makeBar("chart-querigmatico", querigmatic.length ? querigmatic : [["Nenhuma etapa informada", 0]], true);
  const sacraments = countBy(rows, row => row._sacraments);
  makeBar("chart-sacraments", sacraments.length ? sacraments : [["Nenhum informado", 0]], true);
  makeBar("chart-marital", countBy(rows, row => row[FIELD.marital]), true);
  makeDoughnut("chart-experience", [["Estreantes", rows.filter(row => !row._veteran).length], ["Já participou", rows.filter(row => row._veteran).length]]);
}

function appendBadge(parent, text, className) {
  const badge = document.createElement("span");
  badge.className = className; badge.textContent = text; parent.append(badge);
}

function visibleTableRows(rows = filteredRows(), includeAttentionFilter = true) {
  const search = fold($("#search-input").value);
  const attentionOnly = $("#quick-attention")?.checked;
  return rows.filter(row => {
    if (search && !fold(`${row[FIELD.name]} ${row[FIELD.city]}`).includes(search)) return false;
    if (includeAttentionFilter && attentionOnly && !row._healthBadges.length && !row._minor) return false;
    return true;
  });
}

function renderTable(rows) {
  const visible = visibleTableRows(rows);
  const body = $("#registrants-body");
  body.replaceChildren();
  $("#table-count").textContent = String(visible.length);
  $("#empty-table").hidden = visible.length > 0;
  for (const record of visible) {
    const tr = document.createElement("tr");
    tr.tabIndex = 0;
    tr.setAttribute("aria-label", `Ver detalhes de ${record[FIELD.name]}`);
    tr.addEventListener("click", () => openRegistrant(record));
    tr.addEventListener("keydown", event => {
      if (event.key === "Enter" || event.key === " ") { event.preventDefault(); openRegistrant(record); }
    });

    const nameCell = document.createElement("td");
    const person = document.createElement("span");
    person.className = "person-name"; person.textContent = record[FIELD.name] || "Sem nome";
    const city = document.createElement("small"); city.textContent = record[FIELD.city] || "Cidade não informada";
    person.append(city); nameCell.append(person);
    const ageCell = document.createElement("td");
    if (record._age === null) ageCell.textContent = "—";
    else appendBadge(ageCell, `${record._age} anos`, record._minor ? "age-badge minor" : "age-badge");
    const cells = [nameCell, ageCell];
    const origin = document.createElement("td");
    origin.textContent = `${record[FIELD.diocese]}${record[FIELD.city] ? ` · ${record[FIELD.city]}` : ""}`;
    cells.push(origin);
    const statusCell = document.createElement("td");
    const status = clean(record[FIELD.status]) || "Não informado";
    appendBadge(statusCell, status, `status-badge ${fold(status) === "ok" ? "status-ok" : "status-pending"}`);
    cells.push(statusCell);
    const ministry = document.createElement("td"); ministry.textContent = record._ministries.join(", ") || "—";
    cells.push(ministry);
    const veteran = document.createElement("td");
    appendBadge(veteran, record._veteran ? "Já participou" : "Estreante", record._veteran ? "veteran-badge" : "status-badge");
    cells.push(veteran);
    const letterCell = document.createElement("td");
    const letterLabels = { delivered: "Entregue", pending: "Pendente", coordinator: "Coordenador (Isento)" };
    const letterClasses = { delivered: "status-ok", pending: "status-pending", coordinator: "status-coordinator" };
    appendBadge(letterCell, letterLabels[record._letterStatus], `status-badge ${letterClasses[record._letterStatus]}`);
    const driveUrl = safeDriveUrl(record._driveLink);
    if (driveUrl) {
      const driveLink = document.createElement("a");
      driveLink.className = "drive-link";
      driveLink.href = driveUrl;
      driveLink.target = "_blank";
      driveLink.rel = "noopener noreferrer";
      driveLink.textContent = "Pasta Drive";
      driveLink.addEventListener("click", event => event.stopPropagation());
      letterCell.append(document.createElement("br"), driveLink);
    }
    cells.push(letterCell);
    const healthCell = document.createElement("td");
    const health = document.createElement("div"); health.className = "health-list";
    record._healthBadges.forEach(label => appendBadge(health, label, label.startsWith("Acomp.") ? "health-badge health-psych" : "health-badge"));
    if (!record._healthBadges.length) { const none = document.createElement("span"); none.className = "no-alert"; none.textContent = "Nenhum alerta"; health.append(none); }
    healthCell.append(health);
    cells.push(healthCell);
    tr.append(...cells);
    body.append(tr);
  }
}

function renderLetterSection(rows) {
  const container = $("#letters-dioceses");
  container.replaceChildren();
  const groups = new Map();
  for (const record of rows) {
    const diocese = clean(record[FIELD.diocese]) || "Não informada";
    if (!groups.has(diocese)) groups.set(diocese, []);
    groups.get(diocese).push(record);
  }
  const entries = [...groups.entries()].sort(([left], [right]) => left.localeCompare(right, "pt-BR"));
  $("#letters-empty").hidden = entries.length > 0;

  for (const [diocese, people] of entries) {
    const counts = {
      delivered: people.filter(record => record._letterStatus === "delivered").length,
      pending: people.filter(record => record._letterStatus === "pending").length,
      coordinator: people.filter(record => record._letterStatus === "coordinator").length
    };
    const folderUrl = people.map(record => safeDriveUrl(record._driveLink)).find(Boolean) || "";
    const card = document.createElement("article");
    card.className = "letter-diocese-card";
    const heading = document.createElement("div");
    heading.className = "letter-diocese-heading";
    const headingCopy = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = diocese;
    const summary = document.createElement("p");
    summary.className = "letter-counts";
    summary.textContent = `${counts.delivered} entregues · ${counts.pending} pendentes · ${counts.coordinator} coordenadores`;
    headingCopy.append(title, summary);
    heading.append(headingCopy);
    if (folderUrl) {
      const folderLink = document.createElement("a");
      folderLink.className = "drive-folder-button";
      folderLink.href = folderUrl;
      folderLink.target = "_blank";
      folderLink.rel = "noopener";
      folderLink.textContent = "Abrir Pasta no Google Drive";
      heading.append(folderLink);
    }

    const table = document.createElement("table");
    table.className = "letter-roster";
    table.innerHTML = "<thead><tr><th>Inscrito</th><th>Status da carta</th><th></th></tr></thead>";
    const body = document.createElement("tbody");
    for (const person of people) {
      const row = document.createElement("tr");
      const nameCell = document.createElement("td");
      nameCell.textContent = person[FIELD.name] || "Sem nome";
      const statusCell = document.createElement("td");
      const labels = { delivered: "Entregue", pending: "Pendente", coordinator: "Coordenador" };
      appendBadge(statusCell, labels[person._letterStatus], `letter-badge ${person._letterStatus}`);
      const linkCell = document.createElement("td");
      linkCell.className = "letter-link-cell";
      const driveUrl = safeDriveUrl(person._driveLink) || folderUrl;
      if (driveUrl) {
        const driveLink = document.createElement("a");
        driveLink.className = "drive-link";
        driveLink.href = driveUrl;
        driveLink.target = "_blank";
        driveLink.rel = "noopener";
        driveLink.textContent = "Abrir pasta";
        linkCell.append(driveLink);
      } else {
        const none = document.createElement("span");
        none.className = "no-drive-link";
        none.textContent = "—";
        linkCell.append(none);
      }
      row.append(nameCell, statusCell, linkCell);
      body.append(row);
    }
    table.append(body);
    card.append(heading, table);
    container.append(card);
  }
}

function safeDriveUrl(value) {
  if (!value) return "";
  try {
    const url = new URL(value);
    return url.protocol === "https:" ? url.href : "";
  } catch {
    return "";
  }
}

function openRegistrant(record) {
  $("#dialog-title").textContent = record[FIELD.name] || "Inscrito";
  const content = $("#dialog-content");
  content.replaceChildren();
  const fields = Object.keys(record).filter(key => !key.startsWith("_"));
  const grid = document.createElement("dl"); grid.className = "detail-grid";
  for (const field of fields) {
    const item = document.createElement("div"); item.className = "detail-item";
    if (field.length > 55) item.classList.add("wide");
    const term = document.createElement("dt"); term.textContent = field;
    const value = document.createElement("dd"); value.textContent = clean(record[field]) || "Não informado";
    item.append(term, value); grid.append(item);
  }
  const group = document.createElement("section"); group.className = "detail-group";
  const heading = document.createElement("h3"); heading.textContent = "Informações da inscrição";
  group.append(heading, grid); content.append(group);
  $("#registrant-dialog").showModal();
}

function addFilterOptions(selector, values) {
  const select = $(selector);
  while (select.options.length > 1) select.remove(1);
  for (const value of values) {
    const option = document.createElement("option"); option.value = value; option.textContent = value; select.append(option);
  }
}

function renderDashboard() {
  const rows = filteredRows();
  setKpis(rows);
  renderCharts(rows);
  renderTable(rows);
  renderLetterSection(rows);
}

function populateFilters() {
  addFilterOptions("#filter-diocese", [...new Set(registrants.map(row => row[FIELD.diocese]))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-status", [...new Set(registrants.map(row => row[FIELD.status]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-sex", [...new Set(registrants.map(row => row[FIELD.sex]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
}

function readWorksheetRows(worksheet) {
  const reference = worksheet["!ref"];
  if (!reference) return [];
  const range = XLSX.utils.decode_range(reference);
  const headers = [];
  for (let column = range.s.c; column <= range.e.c; column += 1) {
    const cell = worksheet[XLSX.utils.encode_cell({ r: range.s.r, c: column })];
    headers.push(clean(cell?.v ?? cell?.w ?? ""));
  }

  const rows = [];
  for (let rowNumber = range.s.r + 1; rowNumber <= range.e.r; rowNumber += 1) {
    const row = {};
    const formulas = {};
    headers.forEach((header, offset) => {
      if (!header) return;
      const cell = worksheet[XLSX.utils.encode_cell({ r: rowNumber, c: range.s.c + offset })];
      row[header] = cell?.v ?? "";
      if (cell?.f) formulas[normalizedHeader(header)] = cell.f;
    });
    if (Object.values(row).some(value => value !== "" && value !== null)) {
      row.__sheetRowNumber = rowNumber + 1;
      row.__formulas = formulas;
      rows.push(row);
    }
  }
  return rows;
}

function valueForHeader(row, ...headers) {
  const wanted = new Set(headers.map(normalizedHeader));
  const key = Object.keys(row).find(header => wanted.has(normalizedHeader(header)));
  return key ? row[key] : "";
}

function formulaSourceRow(formulas, mainSheetName) {
  for (const formula of Object.values(formulas || {})) {
    const expression = String(formula).replace(/^=/, "");
    const pattern = /(?:'((?:[^']|'')+)'|([^'!]+))!\$?[A-Z]{1,3}\$?(\d+)/gi;
    let match;
    while ((match = pattern.exec(expression))) {
      const sheetName = (match[1] || match[2]).replace(/''/g, "'");
      if (normalizedHeader(sheetName) === normalizedHeader(mainSheetName)) return Number(match[3]);
    }
  }
  return null;
}

function mergeLetterSheet(mainRows, letterRows, mainSheetName) {
  const mainBySheetRow = new Map(mainRows.map(row => [Number(row.__sheetRowNumber), row]));
  const byIdentity = new Map();
  const byName = new Map();
  for (const row of mainRows) {
    const code = fold(valueForHeader(row, FIELD.registrationCode));
    if (code) byIdentity.set(`code:${code}`, row);
    const email = fold(valueForHeader(row, "Email"));
    if (email) byIdentity.set(`email:${email}`, row);
    const name = fold(valueForHeader(row, FIELD.name));
    if (name) {
      const entries = byName.get(name) || [];
      entries.push(row);
      byName.set(name, entries);
    }
  }

  const lettersByRow = new Map();
  for (const letterRow of letterRows) {
    let mainRowNumber = formulaSourceRow(letterRow.__formulas, mainSheetName);
    let mainRow = mainRowNumber === null ? null : mainBySheetRow.get(mainRowNumber);

    if (!mainRow) {
      const reference = clean(valueForHeader(letterRow, "Referência"));
      if (/^\d+$/.test(reference)) mainRow = mainBySheetRow.get(Number(reference)) || null;
      const code = fold(valueForHeader(letterRow, FIELD.registrationCode, "Código"));
      if (!mainRow && code) mainRow = byIdentity.get(`code:${code}`) || null;
      const email = fold(valueForHeader(letterRow, "Email"));
      if (!mainRow && email) mainRow = byIdentity.get(`email:${email}`) || null;
      if (!mainRow && /^\d+$/.test(code)) mainRow = mainBySheetRow.get(Number(code)) || null;
    }
    if (!mainRow) {
      const name = fold(valueForHeader(letterRow, FIELD.name));
      const candidates = byName.get(name) || [];
      const diocese = fold(valueForHeader(letterRow, "Arqui/Diocese", FIELD.diocese));
      const matchingDiocese = candidates.filter(row =>
        !diocese || fold(valueForHeader(row, FIELD.diocese)) === diocese
      );
      if (matchingDiocese.length === 1) mainRow = matchingDiocese[0];
      else if (candidates.length === 1) mainRow = candidates[0];
    }
    if (!mainRow) mainRow = mainBySheetRow.get(Number(letterRow.__sheetRowNumber)) || null;
    if (!mainRow) continue;

    const mainRowKey = Number(mainRow.__sheetRowNumber);
    const letter = valueForHeader(letterRow, FIELD.letter);
    const drive = valueForHeader(letterRow, FIELD.drive);
    const previous = lettersByRow.get(mainRowKey) || {};
    lettersByRow.set(mainRowKey, {
      letter: clean(letter) ? letter : previous.letter,
      drive: clean(drive) ? drive : previous.drive
    });
  }

  return mainRows.map(row => {
    const match = lettersByRow.get(Number(row.__sheetRowNumber));
    if (!match) return row;
    return {
      ...row,
      [FIELD.letter]: clean(match.letter) ? match.letter : valueForHeader(row, FIELD.letter),
      [FIELD.drive]: clean(match.drive) ? match.drive : valueForHeader(row, FIELD.drive)
    };
  });
}

async function loadFile(file) {
  const status = $("#load-status");
  status.classList.remove("error");
  status.textContent = "Lendo o arquivo localmente…";
  try {
    if (!window.Chart) throw new Error("Não foi possível carregar a biblioteca de gráficos.");
    const extension = file.name.toLocaleLowerCase("pt-BR").split(".").pop();
    let rows;
    if (extension === "csv") {
      if (!window.Papa) throw new Error("Não foi possível carregar o leitor de CSV.");
      const text = new TextDecoder("iso-8859-1").decode(await file.arrayBuffer());
      const parsed = Papa.parse(text, { header: true, delimiter: ";", skipEmptyLines: "greedy" });
      if (parsed.errors.length) {
        const error = parsed.errors[0];
        throw new Error(`CSV inválido na linha ${error.row + 1}: ${error.message}`);
      }
      rows = parsed.data;
    } else if (extension === "xlsx" || extension === "xls") {
      if (!window.XLSX) throw new Error("Não foi possível carregar o leitor de Excel.");
      const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true, cellFormula: true });
      if (!workbook.SheetNames.length) throw new Error("A planilha não contém abas para leitura.");
      const lettersSheetName = workbook.SheetNames.find(name => {
        const normalized = normalizedHeader(name);
        return normalized.includes("carta") || normalized.includes("envio");
      });
      const mainSheetName = workbook.SheetNames.find(name => normalizedHeader(name) === "inscricoes") ||
        workbook.SheetNames.find(name => name !== lettersSheetName) ||
        workbook.SheetNames[0];
      rows = readWorksheetRows(workbook.Sheets[mainSheetName]);
      if (lettersSheetName) {
        rows = mergeLetterSheet(rows, readWorksheetRows(workbook.Sheets[lettersSheetName]), mainSheetName);
      }
    } else {
      throw new Error("Selecione um arquivo .xlsx, .xls ou .csv.");
    }
    registrants = rows.map(row => {
      const record = { ...row };
      delete record.__sheetRowNumber;
      delete record.__formulas;
      return normalizeRecord(record);
    })
      .filter(row => fold(row[FIELD.cancelled]) !== "sim" && row[FIELD.name]);
    if (!registrants.length) throw new Error("Não há inscrições ativas no arquivo selecionado.");
    populateFilters();
    $("#dashboard-content").hidden = false;
    status.textContent = `${file.name} · ${registrants.length} inscrições ativas · processadas somente neste navegador.`;
    renderDashboard();
  } catch (error) {
    registrants = [];
    $("#dashboard-content").hidden = true;
    status.textContent = error instanceof Error ? error.message : "Não foi possível processar o arquivo selecionado.";
    status.classList.add("error");
  }
}

$("#excel-file")?.addEventListener("change", event => {
  const input = event.target;
  const file = input.files && input.files[0];
  input.value = "";
  if (file) loadFile(file);
});
["#filter-diocese", "#filter-status", "#filter-sex", "#filter-veteran"].forEach(selector => $(selector).addEventListener("change", renderDashboard));
$("#search-input").addEventListener("input", () => {
  renderTable(filteredRows());
});
$("#quick-attention")?.addEventListener("change", () => renderTable(filteredRows()));
$("#clear-filters").addEventListener("click", () => {
  $("#filter-diocese").value = "";
  $("#filter-status").value = "";
  $("#filter-sex").value = "";
  $("#filter-veteran").value = "";
  $("#search-input").value = "";
  $("#quick-attention").checked = false;
  renderDashboard();
});
$("#top-letters-button")?.addEventListener("click", () => {
  $("#secao-cartas-envio").scrollIntoView({ behavior: "smooth" });
});
$("#back-to-top")?.addEventListener("click", () => {
  $("#topo").scrollIntoView({ behavior: "smooth" });
});
$("#dialog-close").addEventListener("click", () => $("#registrant-dialog").close());
$("#registrant-dialog").addEventListener("click", event => {
  if (event.target === $("#registrant-dialog")) $("#registrant-dialog").close();
});
