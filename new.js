// ====================== TAB SWITCH ======================
function showLedger() {
  document.getElementById("ledgerSection").style.display = "block";
  document.getElementById("denominationSettings").style.display = "none";
  document.getElementById("transactionHistorySection").style.display = "none";
}

function showDenominationSettings() {
  document.getElementById("ledgerSection").style.display = "none";
  document.getElementById("denominationSettings").style.display = "block";
  document.getElementById("transactionHistorySection").style.display = "none";
}

function showTransactionHistory() {
  document.getElementById("transactionHistorySection").style.display = "block";
  document.getElementById("ledgerSection").style.display = "none";
  document.getElementById("denominationSettings").style.display = "none";
}

// ====================== LOAD DENOMINATIONS ======================
const defaultDenominations = [2000, 1000, 500, 200, 100, 50, 20, 10, 5, 1];

function loadDenominationSettings() {
  const saved = JSON.parse(localStorage.getItem("activeDenominations")) || defaultDenominations;
  const settingsContainer = document.getElementById("settingsContainer");

  settingsContainer.querySelectorAll("input[type=checkbox]").forEach((checkbox) => {
    checkbox.checked = saved.includes(parseInt(checkbox.value));
  });

  buildDenominationInputs(saved);
}

function saveDenominationSettings() {
  const selected = Array.from(
    document.querySelectorAll("#settingsContainer input[type=checkbox]:checked")
  ).map((el) => parseInt(el.value));

  localStorage.setItem("activeDenominations", JSON.stringify(selected));
  alert("✅ Denomination settings saved!");
  buildDenominationInputs(selected);
  showLedger();
}

function buildDenominationInputs(denoms) {
  const container = document.getElementById("denominationContainer");
  container.innerHTML = "";

  denoms.forEach((value) => {
    const label = document.createElement("label");
    label.innerHTML = `₹${value} Notes: <input type="number" id="note${value}" min="0" value="0" oninput="calculateTotal()" />`;
    container.appendChild(label);
  });
}

// ====================== TOGGLE PAYMENT METHOD ======================
function togglePaymentMethod() {
  const method = document.getElementById("method").value;
  const cashDetails = document.getElementById("cashDetails");
  const amountInput = document.getElementById("amount");

  if (method === "Cash") {
    cashDetails.style.display = "block";
    amountInput.readOnly = true; // auto-calc
    calculateTotal();
  } else if (method === "UPI") {
    cashDetails.style.display = "none";
    amountInput.readOnly = false; // manual entry allowed
    amountInput.value = "";       // clear previous cash total
  } else {
    cashDetails.style.display = "none";
    amountInput.readOnly = false;
    amountInput.value = "";
  }
}

// ====================== CALCULATE TOTAL CASH ======================
function calculateTotal() {
  const method = document.getElementById("method").value;
  if (method !== "Cash") return; // only calculate for cash

  let total = 0;
  const activeDenoms = JSON.parse(localStorage.getItem("activeDenominations")) || defaultDenominations;

  activeDenoms.forEach((d) => {
    const count = parseInt(document.getElementById(`note${d}`)?.value || 0);
    total += d * count;
  });

  document.getElementById("amount").value = total;
}

// ====================== ADD ENTRY ======================
let balance = 0;
let entryCount = 0;

function addEntry() {
  const date = document.getElementById("date").value;
  const particulars = document.getElementById("particulars").value;
  const type = document.getElementById("transactionType").value;
  const method = document.getElementById("method").value;
  const notes = document.getElementById("notes").value;
  const amount = parseFloat(document.getElementById("amount").value) || 0;

  if (!date || !particulars || !type || !method || amount <= 0) {
    alert("⚠️ Please fill all required fields properly!");
    return;
  }

  // Capture Cash Denominations
  let cashDenominations = '';
  if (method === "Cash") {
    const activeDenoms = JSON.parse(localStorage.getItem("activeDenominations")) || defaultDenominations;
    const denominations = activeDenoms.map((denom) => {
      const count = parseInt(document.getElementById(`note${denom}`)?.value || 0);
      if (count > 0) return `₹${denom} x ${count}`;
      return null;
    }).filter(item => item !== null);
    cashDenominations = denominations.join(', ');
  }

  entryCount++;
  let debit = "";
  let credit = "";
  if (type === "Credit") {
    credit = amount.toFixed(2);
    balance += amount;
  } else {
    debit = amount.toFixed(2);
    balance -= amount;
  }

  const tbody = document.querySelector("#ledgerTable tbody");
  const row = document.createElement("tr");
  row.innerHTML = `
    <td>${entryCount}</td>
    <td>${date}</td>
    <td>${particulars}</td>
    <td>${debit}</td>
    <td>${credit}</td>
    <td>${type === "Credit" ? "Cr" : "Dr"}</td>
    <td>${balance.toFixed(2)}</td>
    <td>${method}</td>
    <td>${notes}</td>
    <td>${cashDenominations}</td>
  `;
  tbody.appendChild(row);

  // Reset fields
  document.getElementById("particulars").value = "";
  document.getElementById("amount").value = "";
  document.getElementById("notes").value = "";
  document.getElementById("method").value = "";
  document.getElementById("transactionType").value = "";
  document.getElementById("cashDetails").style.display = "none";

  // Reset denomination fields
  const activeDenoms = JSON.parse(localStorage.getItem("activeDenominations")) || defaultDenominations;
  activeDenoms.forEach((d) => {
    const input = document.getElementById(`note${d}`);
    if (input) input.value = 0;
  });
}

// ====================== FILTER TRANSACTIONS ======================
function filterTransactions() {
  const fromDate = new Date(document.getElementById("fromDate").value);
  const toDate = new Date(document.getElementById("toDate").value);

  if (!fromDate || !toDate) {
    alert("⚠️ Please select both from and to dates.");
    return;
  }

  const allRows = Array.from(document.querySelectorAll("#ledgerTable tbody tr"));
  const filteredRows = allRows.filter(row => {
    const rowDate = new Date(row.cells[1].innerText);
    return rowDate >= fromDate && rowDate <= toDate;
  });

  const historyTableBody = document.querySelector("#transactionHistoryTable tbody");
  historyTableBody.innerHTML = "";

  filteredRows.forEach((row) => {
    const newRow = row.cloneNode(true);
    historyTableBody.appendChild(newRow);
  });

  if (filteredRows.length === 0) {
    alert("No transactions found for this date range.");
  }
}

// ====================== EXPORT TO EXCEL ======================
function exportTransactionHistory() {
  const historyTable = document.getElementById("transactionHistoryTable");
  const rows = historyTable.querySelectorAll("tbody tr");
  if (rows.length === 0) {
    alert("⚠️ No transactions to export.");
    return;
  }
  const wb = XLSX.utils.table_to_book(historyTable, { sheet: "Transaction History" });
  XLSX.writeFile(wb, "Transaction_History.xlsx");
}

function exportExcel() {
  const table = document.getElementById("ledgerTable");
  const wb = XLSX.utils.table_to_book(table, { sheet: "Ledger" });
  XLSX.writeFile(wb, "Cashier_Ledger.xlsx");
}

// ====================== INIT ======================
window.onload = () => {
  loadDenominationSettings();
  showLedger(); // default tab
};
