"use strict";

const { FIELD, clean, fold, normalizeRecord, readFile, graphRowsFromRecords } = window.JnlDashboardData;
const GRAPH_TRANSFER_KEY = "jnl-2027-graph-data";
const REPORT_DATA = document.getElementById("exported-report-data");
const REPORT_MODE = Boolean(REPORT_DATA);
let registrants = [];

const $ = selector => document.querySelector(selector);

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
  const ageKpi = $("#kpi-age");
  if (ageKpi) ageKpi.innerHTML = `${ages.length ? (ages.reduce((sum, age) => sum + age, 0) / ages.length).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) : "—"}<small> anos</small>`;
  const healthKpi = $("#kpi-health");
  if (healthKpi) healthKpi.textContent = String(rows.filter(row => row._healthAlert).length);
  $("#kpi-veterans").innerHTML = `${rows.length ? Math.round(veterans / rows.length * 100) : 0}<small>%</small>`;
  $("#kpi-veteran-count").textContent = String(veterans);
  $("#kpi-letter-percent").innerHTML = `${eligibleForLetter ? Math.round(lettersDelivered / eligibleForLetter * 100) : 0}<small>%</small>`;
  $("#kpi-letter-count").textContent = String(lettersDelivered);
  $("#kpi-letter-pending").textContent = String(lettersPending);
  $("#kpi-letter-coordinators").textContent = String(lettersCoordinators);
}

function appendBadge(parent, text, className) {
  const badge = document.createElement("span");
  badge.className = className; badge.textContent = text; parent.append(badge);
}

function visibleTableRows(rows = filteredRows()) {
  const search = fold($("#search-input").value);
  return rows.filter(row => {
    if (search && !fold(`${row[FIELD.name]} ${row[FIELD.city]}`).includes(search)) return false;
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
    const cells = [nameCell];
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
  renderTable(rows);
  renderLetterSection(rows);
}

function populateFilters() {
  addFilterOptions("#filter-diocese", [...new Set(registrants.map(row => row[FIELD.diocese]))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-status", [...new Set(registrants.map(row => row[FIELD.status]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
  addFilterOptions("#filter-sex", [...new Set(registrants.map(row => row[FIELD.sex]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR")));
}

function currentFilters() {
  return {
    diocese: $("#filter-diocese").value,
    status: $("#filter-status").value,
    sex: $("#filter-sex").value,
    veteran: $("#filter-veteran").value
  };
}

function restoreFilters(filters = {}) {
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

function storeGraphData() {
  if (REPORT_MODE || !registrants.length) return true;
  try {
    sessionStorage.setItem(GRAPH_TRANSFER_KEY, JSON.stringify({
      version: 1,
      records: graphRowsFromRecords(registrants),
      filters: currentFilters()
    }));
    return true;
  } catch {
    $("#load-status").textContent = "Não foi possível guardar os dados resumidos para a página de gráficos. Você ainda pode abrir essa página e carregar a planilha novamente.";
    $("#load-status").classList.add("error");
    return false;
  }
}

function sanitizedReportRows() {
  const fields = [
    FIELD.name,
    FIELD.status,
    FIELD.sex,
    FIELD.diocese,
    FIELD.city,
    FIELD.ministry,
    FIELD.veteran,
    FIELD.letter,
    FIELD.drive
  ];
  return registrants.map(record => Object.fromEntries(fields.map(field => [field, record[field] || ""])));
}

function inlineStylesheet() {
  for (const sheet of document.styleSheets) {
    if (!sheet.href || !sheet.href.includes("style.css")) continue;
    try {
      return [...sheet.cssRules].map(rule => rule.cssText).join("\n");
    } catch {
      break;
    }
  }
  return "";
}

function escapedInlineScript(source) {
  return source.replace(/<\/script/gi, "<\\/script");
}

async function exportReport() {
  const status = $("#load-status");
  status.classList.remove("error");
  try {
    const stylesheet = inlineStylesheet();
    if (!stylesheet) throw new Error("Não foi possível incorporar o estilo do dashboard ao relatório.");
    const sources = await Promise.all(["dashboard-data.js", "app.js"].map(async filename => {
      const url = new URL(filename, location.href);
      url.searchParams.set("export", String(Date.now()));
      const response = await fetch(url, { cache: "no-store" });
      if (!response.ok) throw new Error(`Não foi possível incorporar ${filename} ao relatório.`);
      return response.text();
    }));
    const reportDocument = document.documentElement.cloneNode(true);
    const reportHead = reportDocument.querySelector("head");
    const reportBody = reportDocument.querySelector("body");

    reportDocument.querySelectorAll("link, script[src]").forEach(element => element.remove());
    reportDocument.querySelectorAll(".topbar-upload, #excel-file, .export-report-button, .charts-link, .final-navigation").forEach(element => element.remove());
    reportDocument.querySelector("#kpi-age")?.closest(".kpi-card")?.remove();
    reportDocument.querySelector("#kpi-health")?.closest(".kpi-card")?.remove();
    reportDocument.querySelector("#registrants-body")?.replaceChildren();
    reportDocument.querySelector("#letters-dioceses")?.replaceChildren();
    reportDocument.querySelector("#dialog-content")?.replaceChildren();
    reportDocument.querySelector("#registrant-dialog")?.removeAttribute("open");
    reportDocument.querySelector("#load-status").textContent = "Relatório local · dados incorporados neste arquivo.";
    reportDocument.querySelector("title").textContent = "Relatório JNL 2027";

    const styleElement = document.createElement("style");
    styleElement.textContent = stylesheet;
    reportHead.append(styleElement);
    const dataElement = document.createElement("script");
    dataElement.id = "exported-report-data";
    dataElement.type = "application/json";
    dataElement.textContent = JSON.stringify(sanitizedReportRows()).replace(/</g, "\\u003c");
    reportHead.append(dataElement);
    const filtersElement = document.createElement("script");
    filtersElement.id = "exported-report-filters";
    filtersElement.type = "application/json";
    filtersElement.textContent = JSON.stringify(currentFilters()).replace(/</g, "\\u003c");
    reportHead.append(filtersElement);

    for (const source of sources) {
      const script = document.createElement("script");
      script.textContent = escapedInlineScript(source);
      reportBody.append(script);
    }

    const blob = new Blob(["<!doctype html>\n", reportDocument.outerHTML], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `relatorio-jnl-2027-${new Date().toISOString().slice(0, 10)}.html`;
    link.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  } catch (error) {
    status.textContent = error instanceof Error ? error.message : "Não foi possível gerar o relatório.";
    status.classList.add("error");
  }
}

async function loadFile(file) {
  const status = $("#load-status");
  status.classList.remove("error");
  status.textContent = "Lendo o arquivo localmente…";
  try {
    registrants = await readFile(file);
    populateFilters();
    $("#dashboard-content").hidden = false;
    document.querySelectorAll(".export-report-button").forEach(button => { button.disabled = false; });
    status.textContent = `${file.name} · ${registrants.length} inscrições ativas · processadas somente neste navegador.`;
    renderDashboard();
    storeGraphData();
  } catch (error) {
    registrants = [];
    $("#dashboard-content").hidden = true;
    document.querySelectorAll(".export-report-button").forEach(button => { button.disabled = true; });
    try {
      sessionStorage.removeItem(GRAPH_TRANSFER_KEY);
    } catch {
      status.textContent = "O arquivo não pôde ser carregado e os dados de gráficos não puderam ser limpos desta sessão.";
      status.classList.add("error");
      return;
    }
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
["#filter-diocese", "#filter-status", "#filter-sex", "#filter-veteran"].forEach(selector => $(selector).addEventListener("change", () => {
  renderDashboard();
  storeGraphData();
}));
$("#search-input").addEventListener("input", () => {
  renderTable(filteredRows());
});
document.querySelectorAll(".charts-link").forEach(link => link.addEventListener("click", event => {
  if (!storeGraphData()) event.preventDefault();
}));
document.querySelectorAll(".export-report-button").forEach(button => button.addEventListener("click", exportReport));
$("#clear-filters").addEventListener("click", () => {
  $("#filter-diocese").value = "";
  $("#filter-status").value = "";
  $("#filter-sex").value = "";
  $("#filter-veteran").value = "";
  $("#search-input").value = "";
  renderDashboard();
  storeGraphData();
});
$("#back-to-top")?.addEventListener("click", () => {
  $("#topo").scrollIntoView({ behavior: "smooth" });
});
$("#dialog-close").addEventListener("click", () => $("#registrant-dialog").close());
$("#registrant-dialog").addEventListener("click", event => {
  if (event.target === $("#registrant-dialog")) $("#registrant-dialog").close();
});

if (REPORT_MODE) {
  try {
    const data = JSON.parse(REPORT_DATA.textContent);
    if (!Array.isArray(data)) throw new Error("Os dados do relatório não estão em um formato válido.");
    registrants = data.map(normalizeRecord).filter(row => row[FIELD.name]);
    if (!registrants.length) throw new Error("O relatório não contém inscrições para exibir.");
    populateFilters();
    const savedFilters = JSON.parse($("#exported-report-filters")?.textContent || "{}");
    restoreFilters(savedFilters);
    $("#dashboard-content").hidden = false;
    $("#load-status").textContent = "Relatório local · dados incorporados neste arquivo.";
    renderDashboard();
  } catch (error) {
    $("#load-status").textContent = error instanceof Error ? error.message : "Não foi possível abrir o relatório.";
    $("#load-status").classList.add("error");
  }
}
