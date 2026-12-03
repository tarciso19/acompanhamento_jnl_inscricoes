"use strict";

const AGE_REFERENCE = new Date(2027, 0, 15);
const FIELD = {
  name: "Nome",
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
  psychiatric: "Faz acompanhamento psiquiátrico?"
};
const HEALTH_FIELDS = [[FIELD.medication, "Medicação"], [FIELD.diagnosis, "Diagnóstico"], [FIELD.allergy, "Alergia"], [FIELD.restriction, "Restrição alimentar"]];
const COLORS = ["#3478c8", "#c49336", "#23856f", "#8062bc", "#e17b5d", "#55a4a0", "#ce6682", "#7186a4"];
const charts = {};
let registrants = [];

const $ = selector => document.querySelector(selector);
const clean = value => String(value ?? "").trim();
const fold = value => clean(value).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLocaleLowerCase("pt-BR");
const isEmptyAnswer = value => ["", "nao", ".", "-"].includes(fold(value));
const isYes = value => ["sim", "yes"].includes(fold(value));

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
  return row;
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
  $("#kpi-total").textContent = rows.length.toLocaleString("pt-BR");
  $("#kpi-ok").textContent = ok.toLocaleString("pt-BR");
  $("#kpi-pending").textContent = pending.toLocaleString("pt-BR");
  $("#kpi-dioceses").textContent = String(dioceses.size);
  $("#kpi-age").innerHTML = `${ages.length ? (ages.reduce((sum, age) => sum + age, 0) / ages.length).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) : "—"}<small> anos</small>`;
  $("#kpi-veterans").innerHTML = `${rows.length ? Math.round(veterans / rows.length * 100) : 0}<small>%</small>`;
  $("#kpi-veteran-count").textContent = String(veterans);
  $("#kpi-health").textContent = String(rows.filter(row => row._healthAlert).length);
}

function makeBar(id, entries, horizontal = false, clickable = false) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "bar",
    data: { labels, datasets: [{ data: entries.map(([, count]) => count), backgroundColor: labels.map((_, i) => COLORS[i % COLORS.length]), borderRadius: 5, maxBarThickness: 25 }] },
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

function makeDoughnut(id, entries) {
  if (charts[id]) charts[id].destroy();
  const labels = entries.map(([label]) => label);
  charts[id] = new Chart(document.getElementById(id), {
    type: "doughnut",
    data: { labels, datasets: [{ data: entries.map(([, count]) => count), backgroundColor: labels.map((_, i) => COLORS[i % COLORS.length]), borderColor: "#fff", borderWidth: 3, hoverOffset: 5 }] },
    options: {
      responsive: true, maintainAspectRatio: false, cutout: "67%",
      plugins: { legend: { position: "right", labels: { color: "#64748a", boxWidth: 9, boxHeight: 9, padding: 11, font: { size: 9 }, usePointStyle: true, pointStyle: "circle" } } }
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

function renderTable(rows) {
  const search = fold($("#search-input").value);
  const attentionOnly = $("#quick-attention").checked;
  const visible = rows.filter(row => {
    if (search && !fold(`${row[FIELD.name]} ${row[FIELD.city]}`).includes(search)) return false;
    if (attentionOnly && !row._healthBadges.length && !row._minor) return false;
    return true;
  });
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
    const origin = document.createElement("td");
    origin.textContent = `${record[FIELD.diocese]}${record[FIELD.city] ? ` · ${record[FIELD.city]}` : ""}`;
    const statusCell = document.createElement("td");
    const status = clean(record[FIELD.status]) || "Não informado";
    appendBadge(statusCell, status, `status-badge ${fold(status) === "ok" ? "status-ok" : "status-pending"}`);
    const ministry = document.createElement("td"); ministry.textContent = record._ministries.join(", ") || "—";
    const veteran = document.createElement("td");
    appendBadge(veteran, record._veteran ? "Já participou" : "Estreante", record._veteran ? "veteran-badge" : "status-badge");
    const healthCell = document.createElement("td");
    const health = document.createElement("div"); health.className = "health-list";
    record._healthBadges.forEach(label => appendBadge(health, label, label.startsWith("Acomp.") ? "health-badge health-psych" : "health-badge"));
    if (!record._healthBadges.length) { const none = document.createElement("span"); none.className = "no-alert"; none.textContent = "Nenhum alerta"; health.append(none); }
    healthCell.append(health);
    tr.append(nameCell, ageCell, origin, statusCell, ministry, veteran, healthCell);
    body.append(tr);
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
  for (const value of values) {
    const option = document.createElement("option"); option.value = value; option.textContent = value; select.append(option);
  }
}

function renderDashboard() {
  const rows = filteredRows();
  setKpis(rows);
  renderCharts(rows);
  renderTable(rows);
}

function populateFilters() {
  addFilterOptions("#filter-diocese", [...new Set(registrants.map(row => row[FIELD.diocese]))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-status", [...new Set(registrants.map(row => row[FIELD.status]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-sex", [...new Set(registrants.map(row => row[FIELD.sex]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
}

async function loadFile(file) {
  const status = $("#load-status");
  status.classList.remove("error");
  status.textContent = "Lendo a planilha localmente…";
  try {
    if (!file.name.toLocaleLowerCase("pt-BR").endsWith(".xlsx")) throw new Error("Selecione um arquivo Excel no formato .xlsx.");
    if (!window.XLSX || !window.Chart) throw new Error("Não foi possível carregar as bibliotecas do dashboard.");
    const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
    const firstSheet = workbook.SheetNames[0];
    if (!firstSheet) throw new Error("A planilha não contém abas para leitura.");
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheet], { defval: "", raw: true });
    registrants = rows.map(normalizeRecord)
      .filter(row => fold(row[FIELD.cancelled]) !== "sim" && row[FIELD.name]);
    if (!registrants.length) throw new Error("Não há inscrições ativas na primeira aba do Excel.");
    populateFilters();
    $("#dashboard-content").hidden = false;
    status.textContent = `${file.name} · ${registrants.length} inscrições ativas · processadas somente neste navegador.`;
    renderDashboard();
  } catch (error) {
    registrants = [];
    $("#dashboard-content").hidden = true;
    status.textContent = error instanceof Error ? error.message : "Não foi possível processar o arquivo Excel.";
    status.classList.add("error");
  }
}

$("#excel-file").addEventListener("change", event => {
  const input = event.target;
  const file = input.files && input.files[0];
  input.value = "";
  if (file) loadFile(file);
});
["#filter-diocese", "#filter-status", "#filter-sex", "#filter-veteran"].forEach(selector => $(selector).addEventListener("change", renderDashboard));
$("#search-input").addEventListener("input", () => renderTable(filteredRows()));
$("#quick-attention").addEventListener("change", () => renderTable(filteredRows()));
$("#clear-filters").addEventListener("click", () => {
  $("#filter-diocese").value = "";
  $("#filter-status").value = "";
  $("#filter-sex").value = "";
  $("#filter-veteran").value = "";
  $("#search-input").value = "";
  $("#quick-attention").checked = false;
  renderDashboard();
});
$("#dialog-close").addEventListener("click", () => $("#registrant-dialog").close());
$("#registrant-dialog").addEventListener("click", event => {
  if (event.target === $("#registrant-dialog")) $("#registrant-dialog").close();
});
