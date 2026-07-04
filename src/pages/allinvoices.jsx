import React, { useEffect, useState, useRef } from "react";
import { useNavigate, useLocation } from "react-router-dom";
import * as XLSX from "xlsx";
import { ToastContainer, toast } from "react-toastify";
import "react-toastify/dist/ReactToastify.css";
import "../style/allinvoices.css";

// Updated formatDate to prevent timezone issues on display
const formatDate = (dateString) => {
  if (!dateString) return "N/A";

  const date = new Date(dateString);

  // Local timezone me le aao (UTC shift hatao)
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");

  return `${day}-${month}-${year}`;
};

const SummaryReport = () => {
  const [invoices, setInvoices] = useState([]);
  const [filteredInvoices, setFilteredInvoices] = useState([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");
  // 🟢 UPDATED: Default status filter based on permissions
  const [statusFilter, setStatusFilter] = useState("");
  const [selectedDate, setSelectedDate] = useState("");
  const [selectedInvoices, setSelectedInvoices] = useState([]);
  const [invoiceStats, setInvoiceStats] = useState({
    total_invoices: 0,
    total_amount: 0,
    total_tax: 0,
  });
  // State to hold user permissions
  const [permissions, setPermissions] = useState({
    all_inv_app: false,
    all_inv_del: false,
  });

  const [isApproving, setIsApproving] = useState(false);

  const navigate = useNavigate();
  const location = useLocation();
  const selectAllCheckboxRef = useRef(null);

  // 🟢 UPDATED: Master invoices (for list)
  const fetchInvoices = async () => {
    try {
      const response = await fetch("http://84.16.235.111:2066/api/invoices-master", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ p_operation: 1 }),
      });

      const data = await response.json();
      if (Array.isArray(data.data)) {
        // 🔴 REMOVED: Initial filtering logic from here
        const filtered = data.data.filter((inv) => inv.excel_data === "N");
        setInvoices(filtered);
      } else {
        console.error("Unexpected response format:", data);
      }
    } catch (error) {
      console.error("Error fetching invoices:", error);
    }
  };

  const exportToExcel = () => {
    if (filteredInvoices.length === 0) {
      toast.warning("⚠️ No invoices available to export.");
      return;
    }

    const dataToExport = filteredInvoices.map((invoice) => ({
      "Invoice No": invoice.invoice_no || "N/A",
      "Customer": invoice.customer || "N/A",
      "Date": new Date(invoice.invoice_date).toLocaleDateString("en-GB"),
      "Amount (PKR)": Number(invoice.total_amount || 0).toLocaleString(),
      "Tax (PKR)": Number(invoice.sales_tax || 0).toLocaleString(),
      "Status": invoice.status || "Pending",
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataToExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Invoices");
    XLSX.writeFile(workbook, `All_Invoices_${new Date().toISOString().split("T")[0]}.xlsx`);
  };

  useEffect(() => {
    const selectedInvoiceObjects = filteredInvoices.filter(invoice =>
      selectedInvoices.includes(invoice.invoice_id)
    );

    const totalAmount = selectedInvoiceObjects.reduce(
      (sum, invoice) => sum + Number(invoice.sub_total || 0),
      0
    );
    const totalTax = selectedInvoiceObjects.reduce(
      (sum, invoice) => sum + Number(invoice.sales_tax || 0),
      0
    );

    setInvoiceStats({
      total_invoices: selectedInvoiceObjects.length,
      total_amount: totalAmount,
      total_tax: totalTax,
    });
  }, [selectedInvoices, filteredInvoices]); // Depend on selectedInvoices and filteredInvoices

  useEffect(() => {
    // Fetch user permissions first
    const storedPermissions = sessionStorage.getItem("userRolePermissions");
    let hasApprovalPermission = false;
    if (storedPermissions) {
      try {
        const parsedPermissions = JSON.parse(storedPermissions);
        hasApprovalPermission = parsedPermissions.all_inv_app === true;
        setPermissions({
          all_inv_app: hasApprovalPermission,
          all_inv_del: parsedPermissions.all_inv_del === true,
        });
        // Set initial status filter based on permission
        if (!hasApprovalPermission) {
          setStatusFilter("Created");
        }
      } catch (e) {
        console.error("Failed to parse permissions from sessionStorage", e);
      }
    }
    // Then, fetch all invoices
    fetchInvoices();
  }, [location.state?.refresh]);

  useEffect(() => {
    // Corrected to use a local date string to prevent timezone conversion issues
    const toDateStr = (d) => {
      if (!d) return "";
      const date = new Date(d);
      const year = date.getFullYear();
      const month = (date.getMonth() + 1).toString().padStart(2, "0");
      const day = date.getDate().toString().padStart(2, "0");
      return `${year}-${month}-${day}`;
    };

    let filtered = invoices.filter(
      (inv) => inv.excel_data === "N" && (inv.fbr_invoice_no === null || inv.fbr_invoice_no === "")
    );

    if (searchTerm.trim() !== "") {
      const term = searchTerm.toLowerCase();
      filtered = filtered.filter(
        (inv) =>
          inv.customer?.toLowerCase().includes(term) ||
          inv.invoice_id?.toString().includes(term)
      );
    }

    if (selectedDate !== "") {
      const selected = toDateStr(selectedDate);
      filtered = filtered.filter((inv) => {
        const invDate = toDateStr(inv.invoice_date);
        return invDate === selected;
      });
    }
    if (startDate !== "") {
      const start = new Date(startDate).setHours(0, 0, 0, 0);
      filtered = filtered.filter((inv) => {
        const invDate = new Date(inv.invoice_date).setHours(0, 0, 0, 0);
        return invDate >= start;
      });
    }

    if (endDate !== "") {
      const end = new Date(endDate).setHours(23, 59, 59, 999);
      filtered = filtered.filter((inv) => {
        const invDate = new Date(inv.invoice_date).getTime();
        return invDate <= end;
      });
    }

    // 🟢 UPDATED: Filtering logic now uses the statusFilter state
    if (statusFilter !== "") {
      filtered = filtered.filter(
        (inv) =>
          (inv.status || "Created").toLowerCase() === statusFilter.toLowerCase()
      );
    }

    setFilteredInvoices(filtered);
  }, [searchTerm, selectedDate, statusFilter, invoices, startDate, endDate]);


  // In AllInvoices.js (jahan se navigate kar rahe ho)
  const handleEdit = async (invoice) => {
    try {
      const response = await fetch("http://84.16.235.111:2066/api/invoices", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ p_operation: 5, p_id: invoice.invoice_id }),
      });

      const data = await response.json();

      if (data.status === "success" && Array.isArray(data.data) && data.data.length > 0) {
        const invoiceDataToEdit = data.data;
        const mainInvoiceInfo = invoiceDataToEdit[0];

        // ✅ navigate with fresh data & unique key
        navigate("/CreateInvoice", {
          state: {
            invoiceId: mainInvoiceInfo.invoice_id,
            invoiceData: invoiceDataToEdit,
            editKey: new Date().getTime(), // 👈 pass as "editKey"
          },
        });
      } else {
        toast.error("❌ Failed to fetch invoice data for editing.");
        console.error("Failed to fetch invoice data:", data.message);
      }
    } catch (error) {
      console.error("Error fetching invoice for editing:", error);
      toast.error("❌ An error occurred while fetching invoice data.");
    }
  };

  const handleView = (invoiceId) => {
    navigate("/ViewInvoice", {
      state: { invoiceId },
    });
  };

  const toggleInvoiceSelection = (invoiceId) => {
    setSelectedInvoices((prev) =>
      prev.includes(invoiceId)
        ? prev.filter((id) => id !== invoiceId)
        : [...prev, invoiceId]
    );
  };

  const toggleSelectAllInvoices = () => {
    if (selectedInvoices.length === filteredInvoices.length && filteredInvoices.length > 0) {
      setSelectedInvoices([]);
    } else {
      setSelectedInvoices(filteredInvoices.map((invoice) => invoice.invoice_id));
    }
  };











const handlePrint = async (invoice) => {
  try {
    // 1. Fetch invoice data from new API
    const response = await fetch("http://84.16.235.111:2066/api/invoices", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        p_operation: 5,
        p_id: invoice.invoice_id, // ✅ Invoice ID dynamically
      }),
    });

    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }

    const data = await response.json();
    console.log("API response:", data);

    // ✅ Get all items from the data array
    const items = data.data || [];

    // ✅ Calculate totals by iterating over all items
    const totalAmount = items.reduce(
      (sum, item) => sum + Number(item.exclusive_tax || 0),
      0
    );
    const salesTax = items.reduce(
      (sum, item) => sum + Number(item.sales_tax || 0),
      0
    );
    const grandTotal = items.reduce(
      (sum, item) => sum + Number(item.total_amount || 0),
      0
    );

    const printWindow = window.open("", "_blank", "width=800,height=1000");

    const numberToWords = (num) => {
      const a = [
        "",
        "One",
        "Two",
        "Three",
        "Four",
        "Five",
        "Six",
        "Seven",
        "Eight",
        "Nine",
        "Ten",
        "Eleven",
        "Twelve",
        "Thirteen",
        "Fourteen",
        "Fifteen",
        "Sixteen",
        "Seventeen",
        "Eighteen",
        "Nineteen",
      ];
      const b = [
        "",
        "",
        "Twenty",
        "Thirty",
        "Forty",
        "Fifty",
        "Sixty",
        "Seventy",
        "Eighty",
        "Ninety",
      ];

      const convert = (n) => {
        if (n < 20) return a[n];
        if (n < 100)
          return b[Math.floor(n / 10)] + (n % 10 ? " " + a[n % 10] : "");
        if (n < 1000)
          return (
            a[Math.floor(n / 100)] +
            " Hundred" +
            (n % 100 ? " and " + convert(n % 100) : "")
          );
        if (n < 100000)
          return (
            convert(Math.floor(n / 1000)) +
            " Thousand" +
            (n % 1000 ? " " + convert(n % 1000) : "")
          );
        if (n < 10000000)
          return (
            convert(Math.floor(n / 100000)) +
            " Lakh" +
            (n % 100000 ? " " + convert(n % 100000) : "")
          );
        return (
          convert(Math.floor(n / 10000000)) +
          " Crore" +
          (n % 10000000 ? " " + convert(n % 10000000) : "")
        );
      };

      const parts = num.toFixed(2).split(".");
      const wholePart = parseInt(parts[0]);
      const decimalPart = Math.round(parseFloat("0." + parts[1]) * 100);

      let words = convert(wholePart);
      if (decimalPart >= 1) {
        words += ` and ${convert(decimalPart)} Paisa`;
      }

      return words + " Only /-";
    };

    // ✅ Generate HTML for each item dynamically
    const itemsHTML = items
      .map((item, index) => {
        const qty = Number(item.qty || 0);
        const unitPrice = Number(item.unit_price || 0);
        const exclusiveTax = Number(item.exclusive_tax || qty * unitPrice);
        const salesTax = Number(item.inclusive_tax || 0);
        const totalInclTax = Number(
          item.item_total_amount || exclusiveTax + salesTax
        );
        return `
          <tr>
            <td>${index + 1}</td>
            <td class="text-left">${item.product_name || "N/A"}</td>
            <td>${qty}</td>
            <td>${item.unit_of_measure || "KGS"}</td>
            <td>${unitPrice.toLocaleString()}</td>
            <td>${exclusiveTax.toLocaleString()}</td>
            <td>${item.st_rate || "N/A"}%</td>
            <td>${salesTax.toLocaleString()}</td>
            <td>${totalInclTax.toLocaleString()}</td>
          </tr>
        `;
      })
      .join("");

    const printContent = `
      <html>
        <head>
          <title>&nbsp;</title>
          <style>
            @page {
              margin: 0;
            }
            body {
              font-family: 'Times New Roman', serif;
              font-size: 12px;
              margin: 30px;
              color: #000;
            }
            .header {
              display: flex;
              align-items: center;
              margin-bottom: 10px;
            }
            .logo img {
              width: 90px;
            }
            .title {
              flex: 1;
              text-align: center;
            }
            .title h2 {
              margin: 0;
            }
            .title h4 {
              margin: 2px 0;
              text-decoration: underline;
            }
            .top-bar {
              display: flex;
              justify-content: space-between;
              margin: 10px 0 4px 0;
              font-size: 13px;
              font-weight: bold;
            }
            
            /* PO/DO Box Styles */
            .po-do-box {
              border: 2px solid #000;
              margin: 10px 0;
              background-color: #fff;
            }
            .po-do-container {
              display: flex;
              align-items: center;
              justify-content: space-between;
              flex-wrap: nowrap;
            }
            .po-do-item {
              flex: 1;
              white-space: nowrap;
              padding: 8px 12px;
              text-align: center;
              position: relative;
            }
            .po-do-item strong {
              font-weight: bold;
            }
            /* Vertical separator lines between items */
            .po-do-item:not(:last-child)::after {
              content: "";
              position: absolute;
              right: 0;
              top: 20%;
              height: 60%;
              width: 1px;
              background-color: #000;
              border-right: 1px solid #000;
            }
            
            table {
              width: 100%;
              border-collapse: collapse;
            }
            .details-table {
              margin-bottom: 12px;
            }
            .details-table th {
              font-weight: bold;
              border: 1px solid #000;
              padding: 4px 6px;
              font-size: 12px;
              text-align: left;
            }
            .details-table td {
              border: 1px solid #000;
              padding: 4px 6px;
              font-size: 12px;
              text-align: left;
            }
            .details-table td:nth-child(2n-1) {
              font-weight: bold;
            }
            .main-table th,
            .main-table td {
              border: 1px solid #000;
              padding: 8px;
              text-align: center;
              font-size: 12px;
              height: 28px;
            }
            .main-table .blank-row td {
              border-top: none;
              border-bottom: none;
              border-left: 1px solid #000;
              border-right: 1px solid #000;
              height: 36px;
            }
            .text-left {
              text-align: left !important;
            }
            .footer {
              margin-top: 24px;
              font-size: 15px;
              font-weight: bold;
            }
            .footer-note {
              margin-top: 18px;
              font-style: italic;
              font-size: 13px;
            }
          </style>
        </head>
        <body>
          <div class="header">
            <div class="logo">
              <img src="logo.jpg" alt="Logo" class="fbr-logo" />
            </div>
            <div class="title">
              <h2>FRONTLINE ENGINEERING (PRIVATE) LIMITED</h2>
              <h4>SALES TAX INVOICE</h4>
            </div>
          </div>

          <div class="top-bar">
            <div>
              Date: ${new Date(invoice.invoice_date)
                .toLocaleDateString("en-GB", {
                  day: "2-digit",
                  month: "short",
                  year: "numeric",
                })
                .replace(/ /g, "-")}
            </div>
            <div>Invoice #: ${invoice.invoice_no}</div>
          </div>

          <!-- PO/DO Information in Box with separator lines -->
          <div class="po-do-box">
            <div class="po-do-container">
              <div class="po-do-item">
                <strong>PO No:</strong> ${invoice.vehicle_no || "N/A"}
              </div>
<div class="po-do-item">
  <strong>PO Date:</strong> ${
    invoice.tax_period
      ? new Date(invoice.tax_period).toLocaleDateString("en-CA")
      : "N/A"
  }
</div>
              <div class="po-do-item">
                <strong>DC No:</strong> ${invoice.payment_mode || "N/A"}
              </div>
              <div class="po-do-item">
                <strong>DC Date:</strong> ${
                  invoice.broker_name
                    ? invoice.broker_name.split("T")[0]
                    : "N/A"
                }
              </div>
            </div>
          </div>

          <table class="details-table">
            <tr>
              <th>Supplier</th>
              <td>Frontline Engineering (Private) Limited.</td>
              <th>Buyer</th>
              <td>${invoice.customer || "N/A"}</td>
            </tr>
            <tr>
              <th>Address</th>
              <td>137/b, Block C Nawab Town Raiwind Road, Lahore</td>
              <th>Address</th>
              <td>${invoice.customer_address || "N/A"}</td>
            </tr>
            <tr>
              <th>NTN</th>
              <td>B331241</td>
              <th>NTN</th>
              <td>${invoice.customer_ntn || "N/A"}</td>
            </tr>
            <tr>
              <th>ST.REG</th>
              <td>3277876323347</td>
              <th>ST.REG</th>
              <td>${invoice.customer_stn || "N/A"}</td>
            </tr>
          </table>

          <table class="main-table">
            <thead>
              <tr>
                <th rowspan="2">Sr#</th>
                <th rowspan="2">Item Description</th>
                <th rowspan="2">Qty</th>
                <th rowspan="2">Unit</th>
                <th rowspan="2">Rate</th>
                <th rowspan="2">Value Exclusive</th>
                <th colspan="2">Sales Tax</th>
                <th rowspan="2">Value Incl. Tax</th>
              </tr>
              <tr>
                <th>%</th>
                <th>Amount</th>
              </tr>
            </thead>
            <tbody>
              ${itemsHTML}

              ${[...Array(Math.max(0, 12 - items.length))]
                .map(
                  () => `
                <tr class="blank-row">
                  <td>&nbsp;</td><td class="text-left">&nbsp;</td><td>&nbsp;</td>
                  <td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>
                  <td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>
                </tr>`
                )
                .join("")}

              <tr>
                <td colspan="5" style="text-align:right;"><strong>Total:</strong></td>
                <td><strong>${totalAmount.toLocaleString()}</strong></td>
                <td></td>
                <td><strong>${Number(invoice.sales_tax).toLocaleString()}</strong></td>
                <td><strong>${Number(invoice.total_amount).toLocaleString()}</strong></td>
              </tr>
            </tbody>
          </table>

          <div class="footer">
            Amount in Words: <span style="font-weight:900;">${numberToWords(
              Math.round(invoice.total_amount)
            )}</span>
          </div>

          <div class="footer-note">
            This is a system generated invoice and does not require signature or stamp.
          </div>

          <script>
            window.onload = function () {
              window.print();
              setTimeout(() => window.close(), 500);
            };
          </script>
        </body>
      </html>
    `;

    printWindow.document.open();
    printWindow.document.write(printContent);
    printWindow.document.close();
  } catch (error) {
    console.error("Error during invoice printing:", error);
    alert("Could not generate invoice. Please try again.");
  }
};


























  const handleBulkDelete = async () => {
    if (selectedInvoices.length === 0) {
      toast.warning("⚠️ Please select at least one invoice to delete.");
      return;
    }

    const confirmDelete = window.confirm(
      "⚠️ Are you sure you want to delete the selected invoices?"
    );
    if (!confirmDelete) return;

    try {
      for (let invoiceId of selectedInvoices) {
        const response = await fetch("http://84.16.235.111:2066/api/invoices", {
          method: "POST", // The API uses POST for deletion with operation code 4
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ p_operation: 4, p_id: invoiceId }),
        });
        const result = await response.json();
        if (result.status !== "success") {
          console.warn(`Invoice ${invoiceId} failed to delete`);
        }
      }

      toast.success("✅ Selected invoices deleted successfully.");
      fetchInvoices();
      setSelectedInvoices([]); // Clear the selection
    } catch (error) {
      console.error("Error deleting invoices:", error);
      toast.error("❌ An error occurred while deleting the invoices.");
    }
  };

  const handleBulkApprove = async () => {
    if (selectedInvoices.length === 0) {
      toast.warning("⚠️ Please select at least one invoice to approve.");
      return;
    }
    // 🆕 Start the loading state
    setIsApproving(true);

    try {
      for (let invoiceId of selectedInvoices) {
        const res = await fetch("http://84.16.235.111:2066/api/status-invoices", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ p_operation: 1, p_id: invoiceId }),
        });

        const result = await res.json();
        if (result.status !== "success") {
          console.warn(`Invoice ${invoiceId} failed to approve`);
        }
      }

      toast.success("✅ Selected invoices approved successfully!");
      fetchInvoices();
      setSelectedInvoices([]);
    } catch (error) {
      console.error("Error approving invoices:", error);
      toast.error("❌ Error occurred while approving invoices.");
    } finally {
      // 🆕 Stop the loading state regardless of success or error
      setIsApproving(false);
    }
  };

  return (
    <div className="invoice-page">
      {/* 🆕 Conditionally render the loader overlay */}
      {isApproving && (
        <div className="loader-container">
          <div className="loader">
            <span></span>
            <span></span>
            <span></span>
          </div>
          <p>Approving Invoices...</p>
        </div>
      )}

      <div className="invoice-card">
        <div className="invoice-header">
          <div>
            <h2>Summary Report</h2>
            <p>Manage and track your invoice records</p>
          </div>
          <button className="new-invoice-btn" onClick={() => navigate("/CreateInvoice")}>
            + New Invoice
          </button>
        </div>

        <div className="invoice-stats">
          <div className="stat-box">
            <span className="label">Total Invoices</span>
            <span className="value">{invoiceStats.total_invoices}</span>
          </div>
          <div className="stat-box">
            <span className="label">Exclusive Amount</span>
            <span className="value green">
              {Number(invoiceStats.total_amount).toLocaleString()}
            </span>
          </div>
          <div className="stat-box">
            <span className="label">Sales Tax</span>
            <span className="value orange">
              {Number(invoiceStats.total_tax).toLocaleString()}
            </span>
          </div>
        </div>

        <div className="filters">
          <input
            type="text"
            placeholder="🔍 Search invoices..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          {/* 🟢 UPDATED: Conditionally render the status filter dropdown */}
          {permissions.all_inv_app ? (
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
            >
              <option value="">All Status</option>
              <option value="Approved">Approved</option>
              <option value="Created">Created</option>
            </select>
          ) : (
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
            >
              <option value="Created">Created</option>
            </select>
          )}

          <div className="date-filter-group">
            <label>
              <input
                type="date"
                value={startDate}
                onChange={(e) => setStartDate(e.target.value)}
              />
            </label>

            <label>
              <input
                type="date"
                value={endDate}
                onChange={(e) => setEndDate(e.target.value)}
              />
            </label>
          </div>

          <button className="export-btn" onClick={exportToExcel}>
            ⬇ Export
          </button>
          {permissions.all_inv_app && (
            <button
              className="approve-btn"
              style={{
                marginLeft: "73%",
                backgroundColor: "#4caf50",
                color: "#fff",
                padding: "6px 12px",
                borderRadius: "4px",
                border: "none",
              }}
              onClick={handleBulkApprove}
              disabled={isApproving} // 🆕 Disable the button while loading
            >
              {/* 🆕 Conditionally render text or loader */}
              {isApproving ? "Approving..." : "✅ Approve"}
            </button>
          )}
          {permissions.all_inv_del && (
            <button
              className="delete-btn"
              style={{
                marginLeft: "10px",
                backgroundColor: "#d9534f",
                color: "#fff",
                padding: "6px 12px",
                borderRadius: "4px",
                border: "none",
              }}
              onClick={handleBulkDelete}
            >
              🗑️ Delete
            </button>
          )}
        </div>

        <div className="invoice-table">
          <div className="table-header">
            <span>Invoice No</span>
            <span>Customer</span>
            <span>Date</span>
            <span>Exclusive Tax</span>
            <span>Sales Tax</span>
            <span>Status</span>
            <span className="actions" style={{ display: "flex", gap: "6px", alignItems: "center" }}>
              <input
                type="checkbox"
                onChange={toggleSelectAllInvoices}
                checked={selectedInvoices.length === filteredInvoices.length && filteredInvoices.length > 0}
                ref={(input) => {
                  if (input) {
                    input.indeterminate =
                      selectedInvoices.length > 0 &&
                      selectedInvoices.length < filteredInvoices.length;
                  }
                }}
              />
              Actions
            </span>
          </div>

          {filteredInvoices.length > 0 ? (
            filteredInvoices.map((invoice, index) => (
              <div className="table-row" key={index}>
                <span>{invoice.invoice_no}</span>
                <span>{invoice.customer}</span>
                <span>
                  {invoice.invoice_date
                    ? (() => {
                      const d = new Date(invoice.invoice_date);
                      const day = String(d.getDate()).padStart(2, "0");
                      const month = d.toLocaleString("en-US", { month: "short" }); // Aug
                      const year = d.getFullYear();
                      return `${day}-${month}-${year}`;
                    })()
                    : "N/A"}
                </span>
                <span>{Number(invoice.sub_total).toLocaleString()}</span>
                <span>{Number(invoice.sales_tax).toLocaleString()}</span>
                <span>{invoice.status || "Pending"}</span>

                <span className="actions">
                  {invoice.status !== "APPROVED" && (
                    <>
                      <button
                        className="icon-btn edit"
                        title="Edit"
                        onClick={() => handleEdit(invoice)}
                      >
                        ✏️
                      </button>
                    </>
                  )}

                  <button
                    className="icon-btn print"
                    title="Print"
                    onClick={() => handlePrint(invoice)}
                  >
                    🖨️
                  </button>
                  <input
                    type="checkbox"
                    checked={selectedInvoices.includes(invoice.invoice_id)}
                    onChange={() => toggleInvoiceSelection(invoice.invoice_id)}
                  />
                </span>
              </div>
            ))
          ) : (
            <div className="no-invoices">
              <div className="icon">📄</div>
              <p>No invoices found</p>
              <small>Create your first invoice to get started</small>
              <div className="create-btn-wrapper">
                <button className="create-btn" onClick={() => navigate("/CreateInvoice")}>
                  + Create Invoice
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
      <ToastContainer position="top-right" autoClose={3000} hideProgressBar={false} />
    </div>
  );
};

export default SummaryReport;