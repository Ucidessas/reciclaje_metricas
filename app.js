const totalKgEl = document.getElementById("totalKg");
const avgKgEl = document.getElementById("avgKg");
const totalUsersEl = document.getElementById("totalUsers");
const tableBody = document.querySelector("#dataTable tbody");

let chart;

// Función que procesa los datos del Excel
function processExcelData(rows) {
  // Filtrar encabezado vacío
  const filtered = rows.filter(r => r.length > 0 && r[0] && r[1]);

  const users = filtered.slice(1).map(row => ({
    nombre: row[0],
    kg: parseFloat(row[1]) || 0
  }));

  renderMetrics(users);
  renderTable(users);
  renderChart(users);
}

function renderMetrics(users) {
  const total = users.reduce((sum, u) => sum + u.kg, 0);
  const avg = users.length ? (total / users.length) : 0;
  totalKgEl.textContent = `${total.toFixed(1)} kg`;
  avgKgEl.textContent = `${avg.toFixed(1)} kg`;
  totalUsersEl.textContent = users.length;
}

function renderTable(users) {
  tableBody.innerHTML = "";
  users.forEach(u => {
    const row = `<tr><td>${u.nombre}</td><td>${u.kg}</td></tr>`;
    tableBody.innerHTML += row;
  });
}

function renderChart(users) {
  const ctx = document.getElementById("userChart").getContext("2d");
  const labels = users.map(u => u.nombre);
  const data = users.map(u => u.kg);

  const colors = [
    "#66bb6a", "#42a5f5", "#ffb74d", "#ba68c8", "#ef5350", "#26a69a", "#fdd835"
  ];

  const backgroundColors = data.map((_, i) => colors[i % colors.length]);

  if (chart) chart.destroy();

  chart = new Chart(ctx, {
    type: "bar",
    data: {
      labels,
      datasets: [{
        label: "Kg reciclados",
        data,
        backgroundColor: backgroundColors,
        borderColor: "#004d40",
        borderWidth: 1
      }]
    },
    options: {
      responsive: true,
      plugins: { legend: { display: false } },
      scales: {
        y: { beginAtZero: true, title: { display: true, text: "Kilogramos" } }
      }
    }
  });
}

// ⚡ Cargar el Excel automáticamente al cargar la página
document.addEventListener("DOMContentLoaded", () => {
  fetch("./datos.xlsx") // Ruta del archivo Excel
    .then(response => response.arrayBuffer())
    .then(data => {
      const workbook = XLSX.read(new Uint8Array(data), { type: "array" });
      const sheetName = workbook.SheetNames[0];
      const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });

      processExcelData(rows);
    })
    .catch(error => console.error("Error al cargar el archivo:", error));
});
