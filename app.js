const STORAGE_KEY = "posicao-frota-historico-v2";
const LEGACY_STORAGE_KEY = "posicao-frota-historico-v1";

const COLS = {
  plate: 1,
  model: 2,
  group: 3,
  agency: 5,
  position: 6,
};

const state = {
  fileName: "",
  rows: [],
  filtered: [],
  checks: new Map(),
  currentStep: "vehicle",
  history: loadHistory(),
};

const els = {
  fileInput: document.querySelector("#fileInput"),
  checkerName: document.querySelector("#checkerName"),
  agencyFilter: document.querySelector("#agencyFilter"),
  positionList: document.querySelector("#positionList"),
  clearPositions: document.querySelector("#clearPositions"),
  searchInput: document.querySelector("#searchInput"),
  startCheck: document.querySelector("#startCheck"),
  fleetList: document.querySelector("#fleetList"),
  fileMeta: document.querySelector("#fileMeta"),
  totalCars: document.querySelector("#totalCars"),
  checkedCars: document.querySelector("#checkedCars"),
  checkedKeys: document.querySelector("#checkedKeys"),
  issuesCount: document.querySelector("#issuesCount"),
  markVisibleOk: document.querySelector("#markVisibleOk"),
  goToKeys: document.querySelector("#goToKeys"),
  finishCheck: document.querySelector("#finishCheck"),
  printReport: document.querySelector("#printReport"),
  vehicleStepTab: document.querySelector("#vehicleStepTab"),
  keyStepTab: document.querySelector("#keyStepTab"),
  historyToggle: document.querySelector("#historyToggle"),
  historyDrawer: document.querySelector("#historyDrawer"),
  closeHistory: document.querySelector("#closeHistory"),
  historySearch: document.querySelector("#historySearch"),
  historyList: document.querySelector("#historyList"),
  carTemplate: document.querySelector("#carTemplate"),
  historyDetailTemplate: document.querySelector("#historyDetailTemplate"),
};

els.fileInput.addEventListener("change", handleFile);
els.startCheck.addEventListener("click", startConference);
els.clearPositions.addEventListener("click", clearPositions);
els.searchInput.addEventListener("input", renderFleet);
els.agencyFilter.addEventListener("change", renderFiltersOnly);
els.markVisibleOk.addEventListener("click", markVisibleOk);
els.goToKeys.addEventListener("click", () => setStep("key"));
els.finishCheck.addEventListener("click", finishConference);
els.printReport.addEventListener("click", shareCurrentPdf);
els.vehicleStepTab.addEventListener("click", () => setStep("vehicle"));
els.keyStepTab.addEventListener("click", () => setStep("key"));
els.historyToggle.addEventListener("click", () => toggleHistory(true));
els.closeHistory.addEventListener("click", () => toggleHistory(false));
els.historySearch.addEventListener("input", renderHistory);

renderHistory();
updateToolbar();
refreshIcons();

async function handleFile(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  if (!window.XLSX) {
    alert("Nao foi possivel carregar o leitor de Excel. Verifique a internet e abra o app novamente.");
    return;
  }

  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, { type: "array", cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: "" });

  state.fileName = file.name;
  state.rows = normalizeRows(matrix);
  state.checks = new Map();
  state.filtered = [];
  state.currentStep = "vehicle";

  hydrateFilters();
  els.fileMeta.textContent = `${file.name} - ${state.rows.length} carros importados`;
  els.searchInput.disabled = false;
  els.startCheck.disabled = state.rows.length === 0;
  updateSummary([]);
  updateToolbar();

  els.fleetList.innerHTML = `
    <div class="welcome">
      <i data-lucide="list-filter"></i>
      <h2>${state.rows.length} carros importados.</h2>
      <p>Escolha a agencia e uma ou mais posicoes, depois inicie a conferencia dos carros.</p>
    </div>
  `;
  refreshIcons();
}

function normalizeRows(matrix) {
  return matrix
    .map((row, index) => ({
      id: `${clean(row[COLS.plate])}-${index}`,
      sourceRow: index + 1,
      plate: clean(row[COLS.plate]).toUpperCase(),
      model: clean(row[COLS.model]),
      group: clean(row[COLS.group]),
      agency: clean(row[COLS.agency]),
      position: clean(row[COLS.position]),
    }))
    .filter((item) => isLikelyPlate(item.plate) && item.position);
}

function hydrateFilters() {
  const agencies = unique(state.rows.map((row) => row.agency));
  const positions = unique(state.rows.map((row) => row.position));

  els.agencyFilter.innerHTML = `<option value="">Todas</option>${agencies
    .map((agency) => `<option value="${escapeHtml(agency)}">${escapeHtml(agency)}</option>`)
    .join("")}`;
  els.agencyFilter.disabled = agencies.length === 0;

  els.positionList.innerHTML = positions
    .map(
      (position) => `
        <label class="position-option">
          <input type="checkbox" value="${escapeHtml(position)}" checked />
          <span>${escapeHtml(position)}</span>
        </label>
      `,
    )
    .join("");
  els.clearPositions.disabled = positions.length === 0;
  els.positionList.querySelectorAll("input").forEach((input) => {
    input.addEventListener("change", renderFiltersOnly);
  });
}

function startConference() {
  state.filtered = getFilteredRows();
  state.currentStep = "vehicle";
  for (const car of state.filtered) {
    if (!state.checks.has(car.id)) {
      state.checks.set(car.id, {
        vehicle: "",
        key: "",
        physicalPosition: car.position,
        note: "",
      });
    }
  }
  renderFleet();
  updateToolbar();
}

function renderFiltersOnly() {
  if (state.filtered.length) {
    startConference();
  }
}

function getFilteredRows() {
  const agency = els.agencyFilter.value;
  const selectedPositions = getSelectedPositions();
  return state.rows.filter((row) => {
    const agencyMatch = !agency || row.agency === agency;
    const positionMatch = selectedPositions.has(row.position);
    return agencyMatch && positionMatch;
  });
}

function renderFleet() {
  const search = clean(els.searchInput.value).toLowerCase();
  const visible = state.filtered.filter((car) => {
    const haystack = [car.plate, car.model, car.group, car.agency, car.position].join(" ").toLowerCase();
    return !search || haystack.includes(search);
  });

  if (!visible.length) {
    els.fleetList.innerHTML = `
      <div class="welcome">
        <i data-lucide="search-x"></i>
        <h2>Nenhum carro encontrado.</h2>
        <p>Revise os filtros selecionados ou a busca digitada.</p>
      </div>
    `;
    updateSummary(state.filtered);
    updateToolbar();
    refreshIcons();
    return;
  }

  els.fleetList.innerHTML = "";
  for (const [position, cars] of groupByPosition(visible)) {
    const groupNode = document.createElement("section");
    groupNode.className = "position-group";
    groupNode.innerHTML = `
      <div class="position-group-header">
        <h3>${escapeHtml(position)}</h3>
        <span>${cars.length} placa${cars.length === 1 ? "" : "s"}</span>
      </div>
    `;

    const groupList = document.createElement("div");
    groupList.className = "position-group-list";

    for (const car of cars) {
      groupList.appendChild(renderCarCard(car));
    }

    groupNode.appendChild(groupList);
    els.fleetList.appendChild(groupNode);
  }

  updateSummary(state.filtered);
  updateToolbar();
  refreshIcons();
}

function renderCarCard(car) {
  const node = els.carTemplate.content.firstElementChild.cloneNode(true);
  const check = state.checks.get(car.id);
  const isVehicle = state.currentStep === "vehicle";

  node.dataset.id = car.id;
  node.dataset.step = state.currentStep;
  node.querySelector(".plate").textContent = car.plate;
  node.querySelector(".model").textContent = car.model || "Modelo nao informado";
  node.querySelector(".details").textContent = isVehicle
    ? `${car.group || "Grupo nao informado"} | ${car.agency || "Agencia nao informada"} | linha ${car.sourceRow}`
    : "Conferencia da chave";
  node.querySelector(".position-chip").textContent = car.position;

  const physicalPosition = node.querySelector(".physical-position");
  const note = node.querySelector(".note");
  const commentField = node.querySelector(".comment-field");
  physicalPosition.value = check.physicalPosition;
  note.value = check.note;
  commentField.hidden = isVehicle ? check.vehicle !== "nok" : check.key !== "nok";

  physicalPosition.addEventListener("input", () => {
    check.physicalPosition = physicalPosition.value;
    updateSummary(state.filtered);
  });
  note.addEventListener("input", () => {
    check.note = note.value;
  });

  node.querySelectorAll(".segmented").forEach((group) => {
    const kind = group.dataset.kind;
    const disabled = isVehicle ? kind !== "vehicle" : kind !== "key";
    group.querySelectorAll("button").forEach((button) => {
      button.disabled = disabled;
      button.classList.toggle("active", check[kind] === button.dataset.value);
      button.addEventListener("click", () => {
        check[kind] = check[kind] === button.dataset.value ? "" : button.dataset.value;
        renderFleet();
      });
    });
  });

  return node;
}

function markVisibleOk() {
  const visibleIds = Array.from(els.fleetList.querySelectorAll(".car-card")).map((card) => card.dataset.id);
  const kind = state.currentStep === "vehicle" ? "vehicle" : "key";
  for (const id of visibleIds) {
    const check = state.checks.get(id);
    if (check) {
      check[kind] = "ok";
      if (kind === "vehicle" && !check.physicalPosition) {
        const car = state.filtered.find((item) => item.id === id);
        check.physicalPosition = car?.position || "";
      }
    }
  }
  renderFleet();
}

function setStep(step) {
  if (!state.filtered.length) return;
  if (step === "key" && !hasCompletedVehicleCheck()) {
    alert("Antes de conferir as chaves, marque OK ou NOK para todos os carros selecionados.");
    return;
  }
  state.currentStep = step;
  renderFleet();
}

function hasCompletedVehicleCheck() {
  return state.filtered.length > 0 && state.filtered.every((car) => state.checks.get(car.id)?.vehicle);
}

function finishConference() {
  const cars = state.filtered;
  if (!cars.length) return;

  const uncheckedVehicles = cars.filter((car) => !state.checks.get(car.id)?.vehicle).length;
  const uncheckedKeys = cars.filter((car) => !state.checks.get(car.id)?.key).length;
  if (uncheckedVehicles || uncheckedKeys) {
    const proceed = confirm(
      `Ainda existem ${uncheckedVehicles} carros e ${uncheckedKeys} chaves sem marcacao. Deseja finalizar mesmo assim?`,
    );
    if (!proceed) return;
  }

  const record = buildConferenceRecord(cars);

  state.history.unshift(record);
  state.history = state.history.slice(0, 100);
  saveHistory();
  renderHistory();
  sharePdf(record);
  alert("Conferencia finalizada e salva no historico. O arquivo PDF foi gerado.");
}

function buildConferenceRecord(cars, id = crypto.randomUUID()) {
  return {
    id,
    name: defaultConferenceName(),
    checker: clean(els.checkerName.value) || "Nao informado",
    fileName: state.fileName,
    date: new Date().toISOString(),
    agency: els.agencyFilter.value || "Todas",
    positions: [...getSelectedPositions()],
    total: cars.length,
    checkedVehicles: cars.filter((car) => state.checks.get(car.id)?.vehicle).length,
    checkedKeys: cars.filter((car) => state.checks.get(car.id)?.key).length,
    issues: cars.filter((car) => hasIssue(car)).length,
    rows: cars.map((car) => ({ ...car, check: { ...state.checks.get(car.id) } })),
  };
}

function hasIssue(car) {
  const check = state.checks.get(car.id);
  if (!check) return true;
  const physicalMismatch = clean(check.physicalPosition).toLowerCase() !== clean(car.position).toLowerCase();
  return check.vehicle !== "ok" || check.key !== "ok" || physicalMismatch;
}

function updateSummary(rows) {
  const total = rows.length;
  const checkedVehicles = rows.filter((car) => state.checks.get(car.id)?.vehicle).length;
  const checkedKeys = rows.filter((car) => state.checks.get(car.id)?.key).length;
  const issues = rows.filter((car) => state.checks.has(car.id) && hasIssue(car)).length;

  els.totalCars.textContent = total;
  els.checkedCars.textContent = checkedVehicles;
  els.checkedKeys.textContent = checkedKeys;
  els.issuesCount.textContent = issues;
}

function updateToolbar() {
  const hasSelection = state.filtered.length > 0;
  const isVehicle = state.currentStep === "vehicle";
  const isKey = state.currentStep === "key";

  els.markVisibleOk.disabled = !hasSelection;
  els.goToKeys.disabled = !hasSelection || isKey || !hasCompletedVehicleCheck();
  els.finishCheck.disabled = !hasSelection || !isKey;
  els.printReport.disabled = !hasSelection;
  els.keyStepTab.disabled = !hasSelection || !hasCompletedVehicleCheck();

  els.vehicleStepTab.classList.toggle("active", isVehicle);
  els.keyStepTab.classList.toggle("active", isKey);
  els.vehicleStepTab.setAttribute("aria-selected", String(isVehicle));
  els.keyStepTab.setAttribute("aria-selected", String(isKey));
  els.markVisibleOk.innerHTML = isVehicle
    ? `<i data-lucide="check-check"></i> OK carros visiveis`
    : `<i data-lucide="check-check"></i> OK chaves visiveis`;
  refreshIcons();
}

function downloadCurrentPdf() {
  if (!state.filtered.length) return;
  downloadPdf(buildConferenceRecord(state.filtered, "relatorio-atual"));
}

function shareCurrentPdf() {
  if (!state.filtered.length) return;
  sharePdf(buildConferenceRecord(state.filtered, "relatorio-atual"));
}

function downloadPdf(record) {
  const pdf = createPdfFile(record);
  if (!pdf) return;
  downloadBlob(pdf.blob, pdf.fileName);
}

async function sharePdf(record) {
  const pdf = createPdfFile(record);
  if (!pdf) return;

  const file = new File([pdf.blob], pdf.fileName, { type: "application/pdf" });
  const canShareFile = Boolean(navigator.canShare?.({ files: [file] }));

  if (canShareFile) {
    try {
      await navigator.share({
        files: [file],
        title: "Relatorio Posicao da Frota",
        text: "Arquivo PDF da conferencia da frota.",
      });
      return;
    } catch (error) {
      if (error?.name === "AbortError") return;
    }
  }

  downloadBlob(pdf.blob, pdf.fileName);
}

function createPdfFile(record) {
  const doc = createPdfDocument(record);
  if (!doc) return null;
  return {
    blob: doc.output("blob"),
    fileName: pdfFileName(record),
  };
}

function downloadBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.rel = "noopener";
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function createPdfDocument(record) {
  const JsPdf = window.jspdf?.jsPDF;
  if (!JsPdf) {
    openPrintableReport(record);
    return null;
  }

  const doc = new JsPdf({ orientation: "portrait", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const margin = 10;
  let y = drawPdfHeader(doc, record, pageWidth, margin);

  for (const [position, rows] of groupReportRowsByPosition(record.rows)) {
    if (y + 14 > pageHeight - margin) {
      y = addPdfPage(doc, record, pageWidth, margin);
    }

    y = drawPdfPositionHeader(doc, position, rows.length, margin, y, pageWidth);

    for (const row of rows) {
      const rowHeight = measurePdfCardHeight(doc, row, pageWidth, margin);
      if (y + rowHeight > pageHeight - margin) {
        y = addPdfPage(doc, record, pageWidth, margin);
        y = drawPdfPositionHeader(doc, position, rows.length, margin, y, pageWidth);
      }
      y = drawPdfCard(doc, row, margin, y, pageWidth, rowHeight);
    }
  }

  return doc;
}

function pdfFileName(record) {
  return `relatorio-posicao-frota-${slug(record.name)}-${new Date(record.date).toISOString().slice(0, 10)}.pdf`;
}

function drawPdfHeader(doc, record, pageWidth, margin) {
  doc.setTextColor(24, 32, 28);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.text("Posicao da Frota", margin, 14);

  doc.setFontSize(10);
  doc.text(record.name, margin, 22);

  doc.setFont("helvetica", "normal");
  doc.setFontSize(8);
  doc.text(`Conferente: ${record.checker || "Nao informado"}`, margin, 28);
  doc.text(`Arquivo: ${record.fileName || "-"}`, margin, 33);
  doc.text(`Agencia: ${record.agency || "-"}`, margin, 38);

  doc.setFont("helvetica", "bold");
  doc.text(
    `Placas: ${record.total} | Carros: ${record.checkedVehicles} | Chaves: ${record.checkedKeys} | Pendencias: ${record.issues}`,
    pageWidth - margin,
    14,
    { align: "right" },
  );
  doc.setFont("helvetica", "normal");
  return 43;
}

function addPdfPage(doc, record, pageWidth, margin) {
  doc.addPage();
  return drawPdfHeader(doc, record, pageWidth, margin);
}

function drawPdfPositionHeader(doc, position, count, margin, y, pageWidth) {
  doc.setFillColor(120, 222, 31);
  doc.setTextColor(24, 32, 28);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(9);
  doc.rect(margin, y, pageWidth - margin * 2, 8, "F");
  doc.text(`${position || "Sem posicao"} - ${count} placa${count === 1 ? "" : "s"}`, margin + 2, y + 5.4);
  doc.setTextColor(24, 32, 28);
  return y + 10;
}

function measurePdfCardHeight(doc, row, pageWidth, margin) {
  const contentWidth = pageWidth - margin * 2 - 4;
  const infoWidth = contentWidth - 42;
  const modelLines = doc.splitTextToSize(`Modelo: ${row.model || "-"}`, infoWidth);
  const noteLines = doc.splitTextToSize(`Observacao: ${row.check?.note || "-"}`, contentWidth - 4);
  return Math.max(36, 31 + modelLines.length * 4 + noteLines.length * 4);
}

function drawPdfCard(doc, row, margin, y, pageWidth, rowHeight) {
  const cardWidth = pageWidth - margin * 2;
  const contentX = margin + 2;
  const issue = rowHasIssue(row);
  const infoX = contentX + 42;
  const infoWidth = cardWidth - 48;
  const modelLines = doc.splitTextToSize(`Modelo: ${row.model || "-"}`, infoWidth);

  doc.setFillColor(255, issue ? 246 : 255, issue ? 244 : 255);
  doc.setDrawColor(issue ? 229 : 223, issue ? 119 : 230, issue ? 107 : 225);
  doc.roundedRect(margin, y, cardWidth, rowHeight - 2, 2, 2, "FD");

  doc.setFont("helvetica", "bold");
  doc.setFontSize(13);
  doc.setTextColor(24, 32, 28);
  doc.text(row.plate || "-", contentX, y + 8);

  doc.setFontSize(8);
  doc.setFont("helvetica", "normal");
  doc.text("PLACA", contentX, y + 13);

  doc.setFont("helvetica", "bold");
  doc.setFontSize(9);
  doc.text(modelLines, infoX, y + 7);

  const detailsY = y + 11 + modelLines.length * 4;
  doc.setFont("helvetica", "normal");
  doc.setFontSize(8);
  doc.text(`Grupo: ${row.group || "-"}`, infoX, detailsY);
  doc.text(`Agencia: ${row.agency || "-"}`, infoX + 46, detailsY);
  doc.text(`Posicao sistema: ${row.position || "-"}`, infoX + 96, detailsY);
  doc.text(`Posicao fisica: ${row.check?.physicalPosition || "-"}`, infoX, detailsY + 7);

  doc.setFont("helvetica", "bold");
  doc.text(`Carro: ${labelStatus(row.check?.vehicle) || "-"}`, infoX + 62, detailsY + 7);
  doc.text(`Chave: ${labelStatus(row.check?.key) || "-"}`, infoX + 94, detailsY + 7);
  doc.text(`Status: ${issue ? "NOK" : "OK"}`, infoX + 128, detailsY + 7);

  doc.setFont("helvetica", "normal");
  const notes = doc.splitTextToSize(`Observacao: ${row.check?.note || "-"}`, cardWidth - 4);
  doc.text(notes, contentX, detailsY + 15);

  return y + rowHeight;
}

function openPrintableReport(record) {
  const reportWindow = window.open("", "_blank");
  if (!reportWindow) {
    alert("Nao foi possivel abrir a janela de impressao. Verifique o bloqueador de pop-ups do navegador.");
    return;
  }

  reportWindow.document.write(`
    <!doctype html>
    <html lang="pt-BR">
      <head>
        <meta charset="UTF-8" />
        <title>${escapeHtml(record.name)}</title>
        <style>
          body { font-family: Arial, sans-serif; color: #18201c; margin: 24px; }
          h1 { margin: 0 0 6px; font-size: 22px; }
          p { margin: 0 0 8px; }
          .position-title { margin: 14px 0 8px; padding: 7px 9px; background: #78DE1F; color: #18201c; font-weight: 700; }
          .report-card { display: grid; grid-template-columns: 118px 1fr; gap: 10px; margin-bottom: 8px; border: 1px solid #dfe6e1; border-radius: 6px; padding: 10px; page-break-inside: avoid; }
          .report-card.issue { border-color: #e5776b; background: #fff6f4; }
          .report-plate strong { display: block; font-size: 22px; }
          .report-plate span { color: #65726b; font-size: 10px; font-weight: 700; }
          .report-info { display: grid; gap: 5px; font-size: 11px; }
          .report-line { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; }
        </style>
      </head>
      <body>
        <h1>Posicao da Frota</h1>
        <p>${escapeHtml(record.name)} | Conferente: ${escapeHtml(record.checker || "Nao informado")} | ${record.total} placas | ${record.issues} pendencias</p>
        ${reportCardsHtml(record)}
      </body>
    </html>
  `);
  reportWindow.document.close();
  reportWindow.focus();
  reportWindow.print();
}

function reportCardsHtml(record) {
  return groupReportRowsByPosition(record.rows)
    .map(
      ([position, rows]) => `
        <section>
          <div class="position-title">${escapeHtml(position || "Sem posicao")} - ${rows.length} placa${rows.length === 1 ? "" : "s"}</div>
          ${rows.map(reportCardHtml).join("")}
        </section>
      `,
    )
    .join("");
}

function reportCardHtml(row) {
  const issue = rowHasIssue(row);
  return `
    <article class="report-card ${issue ? "issue" : ""}">
      <div class="report-plate">
        <strong>${escapeHtml(row.plate)}</strong>
        <span>PLACA</span>
      </div>
      <div class="report-info">
        <strong>Modelo: ${escapeHtml(row.model || "-")}</strong>
        <div class="report-line">
          <span>Grupo: ${escapeHtml(row.group || "-")}</span>
          <span>Agencia: ${escapeHtml(row.agency || "-")}</span>
          <span>Posicao sistema: ${escapeHtml(row.position || "-")}</span>
        </div>
        <div class="report-line">
          <span>Posicao fisica: ${escapeHtml(row.check?.physicalPosition || "-")}</span>
          <span>Carro: ${escapeHtml(labelStatus(row.check?.vehicle) || "-")}</span>
          <span>Chave: ${escapeHtml(labelStatus(row.check?.key) || "-")}</span>
        </div>
        <div class="report-line">
          <strong>Status: ${issue ? "NOK" : "OK"}</strong>
          <span>Observacao: ${escapeHtml(row.check?.note || "-")}</span>
        </div>
      </div>
    </article>
  `;
}

function renderHistory() {
  const search = clean(els.historySearch.value).toLowerCase();
  const records = state.history.filter((item) => historyMatches(item, search));

  if (!records.length) {
    els.historyList.innerHTML = `<p class="empty-note">Nenhuma conferencia encontrada.</p>`;
    return;
  }

  els.historyList.innerHTML = records
    .map(
      (item) => `
        <article class="history-item">
          <h3>${escapeHtml(item.name)}</h3>
          <p>${formatDate(item.date)} | ${escapeHtml(item.checker || "Nao informado")} | ${item.total} placas | ${item.issues} pendencias</p>
          <div class="history-actions">
            <button class="secondary-button" type="button" data-view-history="${item.id}">
              <i data-lucide="eye"></i>
              Ver
            </button>
            <button class="secondary-button" type="button" data-pdf-history="${item.id}">
              <i data-lucide="file-text"></i>
              PDF
            </button>
          </div>
        </article>
      `,
    )
    .join("");

  els.historyList.querySelectorAll("[data-pdf-history]").forEach((button) => {
    button.addEventListener("click", () => {
      const record = state.history.find((item) => item.id === button.dataset.pdfHistory);
      if (record) downloadPdf(record);
    });
  });
  els.historyList.querySelectorAll("[data-view-history]").forEach((button) => {
    button.addEventListener("click", () => {
      const record = state.history.find((item) => item.id === button.dataset.viewHistory);
      if (record) renderHistoryDetail(record);
    });
  });
  refreshIcons();
}

function renderHistoryDetail(record) {
  const node = els.historyDetailTemplate.content.firstElementChild.cloneNode(true);
  node.querySelector("h3").textContent = record.name;
  node.querySelector(".history-summary").innerHTML = `
    <span>${formatDate(record.date)}</span>
    <span>Conferente: ${escapeHtml(record.checker || "Nao informado")}</span>
    <span>${record.total} placas</span>
    <span>${record.checkedVehicles} carros</span>
    <span>${record.checkedKeys} chaves</span>
    <span>${record.issues} pendencias</span>
  `;
  node.querySelector("tbody").innerHTML = record.rows
    .map(
      (row) => `
        <tr class="${rowHasIssue(row) ? "row-issue" : ""}">
          <td>${escapeHtml(row.plate)}</td>
          <td>${escapeHtml(row.model)}</td>
          <td>${escapeHtml(row.position)}</td>
          <td>${escapeHtml(row.check?.physicalPosition || "")}</td>
          <td>${escapeHtml(labelStatus(row.check?.vehicle))}</td>
          <td>${escapeHtml(labelStatus(row.check?.key))}</td>
        </tr>
      `,
    )
    .join("");
  node.querySelector(".close-detail").addEventListener("click", renderHistory);
  els.historyList.innerHTML = "";
  els.historyList.appendChild(node);
  refreshIcons();
}

function historyMatches(item, search) {
  if (!search) return true;
  const rowText = item.rows
    .map((row) => [row.plate, row.model, row.group, row.agency, row.position, row.check?.note].join(" "))
    .join(" ");
  return [item.name, item.checker, item.fileName, item.agency, formatDate(item.date), rowText]
    .join(" ")
    .toLowerCase()
    .includes(search);
}

function rowHasIssue(row) {
  const check = row.check || {};
  const physicalMismatch = clean(check.physicalPosition).toLowerCase() !== clean(row.position).toLowerCase();
  return check.vehicle !== "ok" || check.key !== "ok" || physicalMismatch;
}

function getSelectedPositions() {
  return new Set(Array.from(els.positionList.querySelectorAll("input:checked")).map((input) => input.value));
}

function clearPositions() {
  els.positionList.querySelectorAll("input").forEach((input) => {
    input.checked = false;
  });
  renderFiltersOnly();
}

function loadHistory() {
  try {
    const current = localStorage.getItem(STORAGE_KEY);
    const legacy = localStorage.getItem(LEGACY_STORAGE_KEY);
    return JSON.parse(current || legacy || "[]");
  } catch {
    return [];
  }
}

function saveHistory() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state.history));
}

function toggleHistory(open) {
  els.historyDrawer.classList.toggle("open", open);
  els.historyDrawer.setAttribute("aria-hidden", String(!open));
  if (open) {
    els.historySearch.focus();
  }
}

function unique(values) {
  return [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR"));
}

function clean(value) {
  return String(value ?? "").replace(/\s+/g, " ").trim();
}

function isLikelyPlate(value) {
  const compact = value.replace(/[^A-Z0-9]/gi, "").toUpperCase();
  return /^[A-Z]{3}[0-9][A-Z0-9][0-9]{2}$/.test(compact);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function labelStatus(value) {
  if (value === "ok") return "OK";
  if (value === "nok") return "NOK";
  return "";
}

function groupReportRowsByPosition(rows) {
  const groups = new Map();
  for (const row of rows) {
    const position = row.position || "Sem posicao";
    if (!groups.has(position)) {
      groups.set(position, []);
    }
    groups.get(position).push(row);
  }
  return [...groups.entries()];
}

function groupByPosition(rows) {
  const groups = new Map();
  for (const row of rows) {
    if (!groups.has(row.position)) {
      groups.set(row.position, []);
    }
    groups.get(row.position).push(row);
  }

  const selectedOrder = [...getSelectedPositions()].filter((position) => groups.has(position));
  const remainingOrder = [...groups.keys()].filter((position) => !selectedOrder.includes(position));
  return [...selectedOrder, ...remainingOrder].map((position) => [position, groups.get(position)]);
}

function slug(value) {
  return clean(value)
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-|-$/g, "")
    .slice(0, 40);
}

function formatDate(value) {
  return new Intl.DateTimeFormat("pt-BR", {
    dateStyle: "short",
    timeStyle: "short",
  }).format(new Date(value));
}

function defaultConferenceName() {
  return `Conferencia da frota - ${formatDate(new Date().toISOString())}`;
}

function refreshIcons() {
  if (window.lucide) {
    window.lucide.createIcons();
  }
}
