document.addEventListener("DOMContentLoaded", () => {
  const searchSection = document.getElementById("searchSection");
  const tableBody = document.querySelector("#recordTable tbody");

  // Toggle Search Section
  document.getElementById("toggleSearch").addEventListener("click", () => {
    searchSection.style.display = (searchSection.style.display === "none" || searchSection.style.display === "") ? "flex" : "none";
  });

  // Load All Records Initially
  fetch("/api/records")
    .then(res => res.json())
    .then(data => populateTable(data));

  // Populate Table Function
  function populateTable(data) {
    tableBody.innerHTML = ""; // Clear Table
    data.forEach((record, index) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${index + 1}</td>
        <td>${record.product_name}</td>
        <td>${record.make}</td>
        <td>${record.model_no}</td>
        <td>${record.rate_pu}</td>
        <td>${record.supplier_name}</td>
        <td>${record.po_no}</td>
        <td>${record.po_date.split('T')[0]}</td>
        <td>${record.site_name}</td>
        <td>
          <a href="/edit/${record.record_id}" class="btn btn-sm btn-warning mb-1">Edit</a>
          <button class="btn btn-sm btn-danger" onclick="deleteRecord(${record.record_id})">Delete</button>
        </td>
      `;
      tableBody.appendChild(tr);
    });
  }

  // Delete Record Function
  window.deleteRecord = function (id) {
    if (confirm("Are you sure you want to delete this tool?")) {
      fetch(`/api/tools/${id}`, { method: "DELETE" })
        .then(res => res.json())
        .then(data => {
          alert(data.message);
          location.reload();
        });
    }
  };

  // Search Button Functionality
  document.getElementById("searchBtn").addEventListener("click", () => {
    const tool = document.getElementById("toolSearch").value.toLowerCase();
    const supplier = document.getElementById("supplierSearch").value.toLowerCase();
    const site = document.getElementById("siteSearch").value.toLowerCase();

    fetch("/api/records")
      .then(res => res.json())
      .then(data => {
        const filtered = data.filter(record => {
          return (tool === "" || record.product_name.toLowerCase().includes(tool)) &&
                 (supplier === "" || record.supplier_name.toLowerCase().includes(supplier)) &&
                 (site === "" || record.site_name.toLowerCase().includes(site));
        });
        populateTable(filtered);
      });
  });

  // Reset Button Functionality
  document.getElementById("resetBtn").addEventListener("click", () => {
    document.getElementById("toolSearch").value = "";
    document.getElementById("supplierSearch").value = "";
    document.getElementById("siteSearch").value = "";
    fetch("/api/records")
      .then(res => res.json())
      .then(data => populateTable(data));
  });
});
