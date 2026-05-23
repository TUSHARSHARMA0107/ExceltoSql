let workbook = null;
let excelData = [];

const excelFile = document.getElementById("excelFile");

const sheetSelect = document.getElementById("sheetSelect");

const tableName = document.getElementById("tableName");

const generateBtn = document.getElementById("generateBtn");

const copyBtn = document.getElementById("copyBtn");

const jumpBtn = document.getElementById("jumpBtn");

const previewTable = document.getElementById("previewTable");

const sqlOutput = document.getElementById("sqlOutput");

const sqlSection = document.getElementById("sqlSection");

const rowCount = document.getElementById("rowCount");

const topBtn = document.getElementById("topBtn");



// EVENTS
excelFile.addEventListener("change", handleFile);

sheetSelect.addEventListener("change", () => {

  tableName.value = sheetSelect.value;

  loadSheet();

});

generateBtn.addEventListener("click", generateSQL);

copyBtn.addEventListener("click", copySQL);

jumpBtn.addEventListener("click", () => {

  sqlSection.scrollIntoView({
    behavior: "smooth"
  });

});




// HANDLE FILE
function handleFile(event) {

  const file = event.target.files[0];

  if (!file) return;

  const reader = new FileReader();

  reader.onload = function(e) {

    const data = new Uint8Array(e.target.result);

    workbook = XLSX.read(data, {
      type: "array"
    });

    // RESET
    sheetSelect.innerHTML = "";

    tableName.innerHTML = "";




    // LOAD SHEETS
    workbook.SheetNames.forEach(sheet => {

      // SHEET
      const sheetOption = document.createElement("option");

      sheetOption.value = sheet;

      sheetOption.textContent = sheet;

      sheetSelect.appendChild(sheetOption);




      // TABLE
      const tableOption = document.createElement("option");

      tableOption.value = sheet;

      tableOption.textContent = sheet;

      tableName.appendChild(tableOption);

    });




    // AUTO SELECT FIRST
    tableName.value = workbook.SheetNames[0];

    loadSheet();

  };

  reader.readAsArrayBuffer(file);

}




// LOAD SHEET
function loadSheet() {

  const selectedSheet = sheetSelect.value;

  const worksheet = workbook.Sheets[selectedSheet];

  excelData = XLSX.utils.sheet_to_json(
    worksheet,
    {
      defval: ""
    }
  );

  rowCount.innerText =
    `${excelData.length} Rows`;

  showPreview(excelData);

}




// SHOW TABLE
function showPreview(data) {

  previewTable.innerHTML = "";

  if (data.length === 0) return;

  const headers = Object.keys(data[0]);

  let headerRow = "<tr>";

  headers.forEach(header => {

    headerRow += `
      <th>${header}</th>
    `;

  });

  headerRow += "</tr>";

  previewTable.innerHTML += headerRow;




  // ROWS
  data.forEach(row => {

    let tr = "<tr>";

    headers.forEach(header => {

      tr += `
        <td>${row[header]}</td>
      `;

    });

    tr += "</tr>";

    previewTable.innerHTML += tr;

  });

}




// GENERATE SQL
function generateSQL() {

  const selectedTable = tableName.value;

  if (!selectedTable) {

    alert("Please select table");

    return;

  }

  if (excelData.length === 0) {

    alert("No data found");

    return;

  }

  const columns = Object.keys(
    excelData[0]
  ).join(", ");




  let bulkValues = [];

  let separateQueries = "";




  // LOOP
  excelData.forEach(row => {

    const values = Object.values(row)
      .map(value => {

        // NULL
        if (
          value === null ||
          value === undefined ||
          value === ""
        ) {

          return "NULL";

        }

        // NUMBER
        if (
          typeof value === "number"
        ) {

          return value;

        }

        // STRING
        return `'${String(value)
          .replace(/'/g, "''")}'`;

      })
      .join(", ");




    // BULK
    bulkValues.push(
      `(${values})`
    );




    // SEPARATE
    separateQueries += `
INSERT INTO ${selectedTable} (${columns})
VALUES (${values});

`;

  });




  // BULK QUERY
  const bulkQuery = `
INSERT INTO ${selectedTable} (${columns})
VALUES
${bulkValues.join(",\n")};
`;




  // FINAL
  const finalOutput = `
==============================
BULK INSERT QUERY
==============================

${bulkQuery}



==============================
SEPARATE INSERT QUERIES
==============================

${separateQueries}
`;




  sqlOutput.value = finalOutput;




  // AUTO SCROLL
  sqlSection.scrollIntoView({
    behavior: "smooth"
  });

}




// COPY
function copySQL() {

  if (!sqlOutput.value.trim()) {

    alert("No SQL found");

    return;

  }

  navigator.clipboard.writeText(
    sqlOutput.value
  );

  copyBtn.innerText = "Copied!";

  setTimeout(() => {

    copyBtn.innerText = "Copy SQL";

  }, 2000);

}

topBtn.addEventListener("click", () => {

  window.scrollTo({
    top: 0,
    behavior: "smooth"
  });

});