"use strict";

(function (global) {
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
  const clean = value => String(value ?? "").trim();
  const fold = value => clean(value).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLocaleLowerCase("pt-BR");
  const normalizedHeader = value => fold(value).replace(/[^a-z0-9]/g, "");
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
      const date = global.XLSX.SSF.parse_date_code(value);
      if (date) return `${String(date.d).padStart(2, "0")}/${String(date.m).padStart(2, "0")}/${date.y}`;
    }
    return value == null ? "" : String(value).trim();
  }

  function letterStatus(value) {
    const normalized = fold(value);
    if (normalized.includes("coord")) return "coordinator";
    if (["sim", "entregue", "true", "ok", "x"].includes(normalized)) return "delivered";
    return "pending";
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

  function readWorksheetRows(worksheet) {
    const reference = worksheet["!ref"];
    if (!reference) return [];
    const range = global.XLSX.utils.decode_range(reference);
    const headers = [];
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      const cell = worksheet[global.XLSX.utils.encode_cell({ r: range.s.r, c: column })];
      headers.push(clean(cell?.v ?? cell?.w ?? ""));
    }

    const rows = [];
    for (let rowNumber = range.s.r + 1; rowNumber <= range.e.r; rowNumber += 1) {
      const row = {};
      const formulas = {};
      headers.forEach((header, offset) => {
        if (!header) return;
        const cell = worksheet[global.XLSX.utils.encode_cell({ r: rowNumber, c: range.s.c + offset })];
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

  async function readFile(file) {
    const extension = file.name.toLocaleLowerCase("pt-BR").split(".").pop();
    let rows;
    if (extension === "csv") {
      if (!global.Papa) throw new Error("Não foi possível carregar o leitor de CSV.");
      const text = new TextDecoder("iso-8859-1").decode(await file.arrayBuffer());
      const parsed = global.Papa.parse(text, { header: true, delimiter: ";", skipEmptyLines: "greedy" });
      if (parsed.errors.length) {
        const error = parsed.errors[0];
        throw new Error(`CSV inválido na linha ${error.row + 1}: ${error.message}`);
      }
      rows = parsed.data;
    } else if (extension === "xlsx" || extension === "xls") {
      if (!global.XLSX) throw new Error("Não foi possível carregar o leitor de Excel.");
      const workbook = global.XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true, cellFormula: true });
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

    const records = rows.map(row => {
      const record = { ...row };
      delete record.__sheetRowNumber;
      delete record.__formulas;
      return normalizeRecord(record);
    }).filter(row => fold(row[FIELD.cancelled]) !== "sim" && row[FIELD.name]);
    if (!records.length) throw new Error("Não há inscrições ativas no arquivo selecionado.");
    return records;
  }

  function graphRowsFromRecords(records) {
    return records.map(row => ({
      diocese: row[FIELD.diocese],
      status: row[FIELD.status],
      sex: row[FIELD.sex],
      veteran: row._veteran,
      ageBand: row._ageBand,
      ministries: row._ministries,
      basic: row[FIELD.basic],
      querigmatic: row._querigmatic,
      sacraments: row._sacraments,
      marital: row[FIELD.marital],
      letterStatus: row._letterStatus
    }));
  }

  global.JnlDashboardData = {
    FIELD,
    clean,
    fold,
    normalizedHeader,
    normalizeRecord,
    countBy,
    readFile,
    graphRowsFromRecords
  };
})(window);
