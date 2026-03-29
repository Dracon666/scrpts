const excelFileInput = document.getElementById("excelFile");
const sheetSelect = document.getElementById("sheetSelect");
const searchInput = document.getElementById("searchInput");
const meta = document.getElementById("meta");
const cardView = document.getElementById("cardView");
const tableView = document.getElementById("tableView");

let workbook = null;
let activeRows = [];
let headers = [];

excelFileInput.addEventListener("change", handleFileUpload);
sheetSelect.addEventListener("change", handleSheetChange);
searchInput.addEventListener("input", renderCurrentView);

function handleFileUpload(event) {
  const file = event.target.files?.[0];
  if (!file) {
    return;
  }

  const reader = new FileReader();
  reader.onload = (loadEvent) => {
    try {
      const data = loadEvent.target.result;
      workbook = XLSX.read(data, { type: "array" });

      updateSheetOptions(workbook.SheetNames);
      sheetSelect.disabled = false;
      searchInput.disabled = false;

      loadSheet(workbook.SheetNames[0], file.name);
    } catch (error) {
      showError(
        "Could not read that file. Please upload a valid .xlsx, .xls, or .csv file."
      );
      console.error(error);
    }
  };

  reader.onerror = () => {
    showError("Failed to read the selected file.");
  };

  reader.readAsArrayBuffer(file);
}

function handleSheetChange() {
  if (!workbook) {
    return;
  }

  loadSheet(sheetSelect.value);
}

function updateSheetOptions(sheetNames) {
  sheetSelect.innerHTML = "";
  sheetNames.forEach((sheetName) => {
    const option = document.createElement("option");
    option.value = sheetName;
    option.textContent = sheetName;
    sheetSelect.appendChild(option);
  });
}

function loadSheet(sheetName, fileName = null) {
  const worksheet = workbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    blankrows: false,
    defval: "",
  });

  if (rawRows.length === 0) {
    headers = [];
    activeRows = [];
    meta.innerHTML = `<p>Sheet <strong>${escapeHtml(
      sheetName
    )}</strong> is empty.</p>`;
    renderCurrentView();
    return;
  }

  headers = rawRows[0].map((cell, index) => {
    const value = String(cell).trim();
    return value === "" ? `Column ${index + 1}` : value;
  });

  activeRows = rawRows.slice(1).map((row) => {
    const item = {};
    headers.forEach((header, index) => {
      item[header] = row[index] ?? "";
    });
    return item;
  });

  const prefix = fileName ? `<strong>${escapeHtml(fileName)}</strong> • ` : "";
  meta.innerHTML = `<p>${prefix}Loaded sheet <strong>${escapeHtml(
    sheetName
  )}</strong> with <strong>${activeRows.length}</strong> rows and <strong>${
    headers.length
  }</strong> columns.</p>`;

  renderCurrentView();
}

function renderCurrentView() {
  const filteredRows = filterRows(activeRows, searchInput.value || "");
  renderCards(filteredRows);
  renderTable(filteredRows);
}

function filterRows(rows, query) {
  const normalizedQuery = query.trim().toLowerCase();
  if (!normalizedQuery) {
    return rows;
  }

  return rows.filter((row) =>
    Object.values(row).some((value) =>
      String(value).toLowerCase().includes(normalizedQuery)
    )
  );
}

function renderCards(rows) {
  cardView.innerHTML = "";
  if (rows.length === 0) {
    cardView.innerHTML = `<p class="empty-state">No matching rows found.</p>`;
    return;
  }

  rows.forEach((row, rowIndex) => {
    const card = document.createElement("article");
    card.className = "card";

    const cardTitle = document.createElement("h3");
    cardTitle.textContent = `Row ${rowIndex + 1}`;
    card.appendChild(cardTitle);

    headers.forEach((header) => {
      const field = document.createElement("p");
      field.innerHTML = `<strong>${escapeHtml(header)}:</strong> ${escapeHtml(
        String(row[header] ?? "")
      )}`;
      card.appendChild(field);
    });

    cardView.appendChild(card);
  });
}

function renderTable(rows) {
  tableView.innerHTML = "";
  if (headers.length === 0) {
    tableView.innerHTML = `<p class="empty-state">No table data available.</p>`;
    return;
  }

  if (rows.length === 0) {
    tableView.innerHTML = `<p class="empty-state">No matching rows found.</p>`;
    return;
  }

  const table = document.createElement("table");
  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");

  headers.forEach((header) => {
    const th = document.createElement("th");
    th.textContent = header;
    headRow.appendChild(th);
  });

  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  rows.forEach((row) => {
    const tr = document.createElement("tr");
    headers.forEach((header) => {
      const td = document.createElement("td");
      td.textContent = String(row[header] ?? "");
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  tableView.appendChild(table);
}

function showError(message) {
  meta.innerHTML = `<p class="error">${escapeHtml(message)}</p>`;
  cardView.innerHTML = `<p class="empty-state">Upload a valid file to continue.</p>`;
  tableView.innerHTML = `<p class="empty-state">Upload a valid file to continue.</p>`;
}

function escapeHtml(value) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}
