import React, { useState, useEffect } from "react";
import { useNavigate } from "react-router-dom";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import "../style/SendFBRInvoices.css";
import ExcelJS from "exceljs";


const SendFBRInvoices = () => {
  const [invoices, setInvoices] = useState([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");
  const [isExporting, setIsExporting] = useState(false); // ✅ FIX: Added missing state

  const navigate = useNavigate();

  useEffect(() => {
    fetchInvoicesFromAPI();
  }, []);

  const fetchInvoicesFromAPI = async () => {
    try {
      const res = await fetch("http://84.16.235.111:2066/api/invoices", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ p_operation: 1 }),
      });
      const data = await res.json();
      const invoicesArray = data?.data || data || [];

      const filtered = invoicesArray.filter((inv) => {
        const excelOK = inv.excel_data?.toUpperCase() === "Y";
        const statusOK = inv.status?.toLowerCase() === "approved";
        const fbrOK = inv.fbr_invoice_no && inv.fbr_invoice_no.trim() !== "";
        return excelOK && statusOK && fbrOK;
      });

      setInvoices(filtered);
    } catch (error) {
      console.error("Failed to fetch invoices:", error);
    }
  };

  const isDateInRange = (dateStr) => {
    if (!startDate && !endDate) return true;
    const invoiceDate = new Date(dateStr.split("T")[0]);
    const from = startDate ? new Date(startDate) : null;
    const to = endDate ? new Date(endDate) : null;

    if (from && to) return invoiceDate >= from && invoiceDate <= to;
    if (from) return invoiceDate >= from;
    if (to) return invoiceDate <= to;

    return true;
  };

  const handleEdit = (invoiceId) => {
    navigate(`/edit-invoice/${invoiceId}`);
  };

  

const handlePrint = async (invoice) => {
  try {
    // 1. Fetch invoice data from the API
    const response = await fetch("http://84.16.235.111:2066/api/invoices", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        p_operation: 5,
        p_id: invoice.invoice_id,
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
    
    // Get FBR invoice number from the first item, if available
    const fbrInvoiceNo = items.length > 0 ? items[0].fbr_invoice_no : "N/A";

    const printWindow = window.open("", "_blank", "width=800,height=1000");

    const formattedDate = new Date().toLocaleDateString("en-GB", {
      day: "2-digit",
      month: "short",
      year: "2-digit",
    }).replace(/ /g, "-");

    const numberToWords = (num) => {
      const a = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven',
        'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve', 'Thirteen',
        'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'
      ];
      const b = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];

      const convert = (n) => {
        if (n < 20) return a[n];
        if (n < 100) return b[Math.floor(n / 10)] + (n % 10 ? ' ' + a[n % 10] : '');
        if (n < 1000) return a[Math.floor(n / 100)] + ' Hundred' + (n % 100 ? ' and ' + convert(n % 100) : '');
        if (n < 100000) return convert(Math.floor(n / 1000)) + ' Thousand' + (n % 1000 ? ' ' + convert(n % 1000) : '');
        if (n < 10000000) return convert(Math.floor(n / 100000)) + ' Lakh' + (n % 100000 ? ' ' + convert(n % 100000) : '');
        return convert(Math.floor(n / 10000000)) + ' Crore' + (n % 10000000 ? ' ' + convert(n % 10000000) : '');
      };

      const parts = num.toFixed(2).split(".");
      const wholePart = parseInt(parts[0]);
      const decimalPart = Math.round(parseFloat("0." + parts[1]) * 100);

      let words = convert(wholePart);
      if (decimalPart >= 1) {
        words += ` and ${convert(decimalPart)} Paisa`;
      }

      return words + ' Only /-';
    };

    // ✅ Generate HTML for each item dynamically
    const itemsHTML = items.map((item, index) => {
      const qty = Number(item.qty || 0);
      const unitPrice = Number(item.unit_price || 0);
      const exclusiveTax = Number(item.exclusive_tax || qty * unitPrice);
      const salesTax = Number(item.sales_tax || 0);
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
    }).join("");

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
            .top-bar-right {
              display: flex;
              gap: 20px;
            }
            table {
              width: 100%;
              border-collapse: collapse;
            }
            .details-table td {
              font-size: 12px;
              border: 1px solid #000;
              padding: 4px;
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
              text-align: left;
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
            .vehicle-no {
              margin: 12px 0;
              font-weight: bold;
            }
            .qr-code-section {
              display: flex;
              justify-content: flex-end;
              margin-top: 20px;
              font-size: 11px;
              text-align: center;
            }
            .qr-code-section img {
              width: 100px;
              height: 100px;
              margin-bottom: 5px;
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
  Date: ${new Date(invoice.invoice_date).toLocaleDateString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
  }).replace(/ /g, "-")}
</div>            <div class="top-bar-right">
              <div>Invoice #: ${invoice.invoice_no}</div>
              <div>FBR Invoice #: ${fbrInvoiceNo || "N/A"}</div>
            </div>
          </div>

          <table class="details-table">
            <tr>
              <td><strong>Supplier Name:</strong> FRONTLINE ENGINEERING (PRIVATE) LIMITED.</td>
              <td><strong>Buyer’s Name:</strong> ${items[0]?.customer || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>Address:</strong>137/b, block c nawab town raiwind road, lahore </td>
              <td><strong>Address:</strong> ${items[0]?.customer_address || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>NTN:</strong>B331241</td>
              <td><strong>NTN:</strong> ${items[0]?.customer_ntn || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>ST.REG:</strong>3277876323347 </td>
              <td><strong>ST.REG:</strong>${items[0]?.customer_stn || "N/A"}</td>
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

              ${
                [...Array(Math.max(0, 12 - items.length))]
                  .map(
                    () => `
                <tr class="blank-row">
                  <td>&nbsp;</td><td class="text-left">&nbsp;</td><td>&nbsp;</td>
                  <td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>
                  <td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>
                </tr>`
                  )
                  .join("")
              }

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
            Amount in Words: <span style="font-weight:900;">${numberToWords(Math.round(invoice.total_amount))}</span>
          </div>

          <div class="footer-note">
            This is a system generated invoice and does not require signature or stamp.
          </div>
          
          <div class="qr-code-section">
            <div id="qrcode"></div>
          </div>

          <script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
          <script>
            window.onload = function () {
              const fbrNumber = "${fbrInvoiceNo}";
              if (fbrNumber && fbrNumber !== "null" && fbrNumber !== "N/A") {
                new QRCode(document.getElementById("qrcode"), {
                  text: fbrNumber,
                  width: 100,
                  height: 100,
                  correctLevel: QRCode.CorrectLevel.H,
                });
              }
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
const handleExportToExcel = async () => {
  setIsExporting(true);
  try {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Invoices");

    // Add and merge the main group headers
    worksheet.addRow([
      "Particulars of Buyers",
      "",
      "",
      "Particulars of Suppliers",
      "",
      "",
      "",
      "Documents",
      "",
      "",
      "",
      "",
      "",
      "Calculation",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "",
      "Exemption, Zero & Reduce Rated Reference",
      "",
      "",
      "",
    ]);

    worksheet.mergeCells("A1:C1");
    worksheet.mergeCells("D1:G1");
    worksheet.mergeCells("H1:L1");
    worksheet.mergeCells("M1:V1");
    worksheet.mergeCells("W1:Y1");

    const groupHeaderRow = worksheet.getRow(1);
    groupHeaderRow.height = 15;

    groupHeaderRow.eachCell((cell) => {
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF6600" },
      };
      cell.font = {
        bold: true,
        color: { argb: "ffffffff" },
      };
      cell.alignment = { vertical: "middle", horizontal: "center" };
      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    });

    // Add the detailed headers
    const headers = [
      "Registration No (Buyers)",
      "Name (Buyers)",
      "Type (Buyers)",
      "Seller Name",
      "Seller NTN",
      "Sale Organization (Province of Supplier)",
      "Destination of Supply (Optional)",
      "InvoiceType",
      "InvoiceNumber",
      "Date",
      "HS Code Description",
      "Sale Type (Req)",
      "Rate (Req)",
      "Quantity",
      "UOM",
      "Value of Sales (Excl. Tax)",
      "Sales Tax / FED in ST Mode",
      "Fixed/Notified/Retail Value",
      "Extra Tax",
      "Further Tax",
      "Total Sales Value (PFAD only)",
      "ST Withheld at Source",
      "SRO No / Schedule No",
      "Item S No",
      "Scenario Id",
      "Reason",
      "Product Name",
      "Validation Details",
      "FBR Invoice No",
    ];

    worksheet.addRow(headers);
    headers.forEach((_, index) => {
      const cell = worksheet.getRow(2).getCell(index + 1);
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF0070C0" },
      };
      cell.font = {
        bold: true,
        color: { argb: "FFFFFFFF" },
      };
      cell.alignment = { vertical: "middle", horizontal: "center" };
      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    });

    // Add data to the worksheet
    let currentRow = 3;
    for (const invoice of invoices) {
      const response = await fetch("http://84.16.235.111:2066/api/invoices", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          p_operation: 5,
          p_id: invoice.invoice_id,
        }),
      });
      const result = await response.json();
      const invoiceItems = result?.data || [];

      if (invoiceItems.length > 0) {
        invoiceItems.forEach((item, index) => {
          const rowData = [
            invoice.customer_ntn || "",
            invoice.customer_name || "",
            invoice.document_type || "",
           invoice.company_name,
            invoice.company_ntn,
            invoice.company_address,
            invoice.customer_address,
            "Sale Invoice",
            invoice.invoice_no,
            invoice.invoice_date ? new Date(invoice.invoice_date).toLocaleDateString("en-CA") : "N/A",
            item.hs_code,
            "Services",
            item.fbr_rate,
            Number(item.qty || 0),
            invoice.unit_of_measure,
            Number(item.exclusive_tax || 0),
            Number(item.inclusive_tax || 0),
            "",
            "",
            "",
            Number(item.total_amount || 0),
            "",
           item.fbr_invoice_ref_no,
            item.fbr_item_sro_no,
            "SN019",
            "",
            item.product_name,
            "",
            invoice.fbr_invoice_no || ""
          ];
          worksheet.addRow(rowData);
          const newRow = worksheet.getRow(currentRow);
          newRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
            cell.border = {
              top: { style: "thin" },
              left: { style: "thin" },
              bottom: { style: "thin" },
              right: { style: "thin" },
            };
          });
          currentRow++;
        });
      }
    }

    // Set column widths
    worksheet.columns = headers.map(() => ({ width: 25 }));

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, "invoices_with_details.xlsx");
  } catch (error) {
    console.error("Failed to export to Excel:", error);
    alert("Error exporting data to Excel.");
  } finally {
    setIsExporting(false);
  }
};

  return (
    <div className="invoice-page">
      <div className="invoice-card">
        <div className="invoice-header">
          <h2>Eligible Invoices</h2>
        </div>

        <div className="filters">
          <input
            type="text"
            placeholder="🔍 Search invoices..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />

          <label>
            <input
              type="date"
              placeholder="Start date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
            />
          </label>

          <label>
            <input
              type="date"
              placeholder="End date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
            />
          </label>
          <button onClick={handleExportToExcel} className="export-btn" disabled={isExporting}>
            {isExporting ? "Exporting..." : "Export to Excel"}
          </button>
        </div>

        <div className="invoice-table">
          {invoices.length === 0 ? (
            <div className="no-invoices">
              <div className="icon">📄</div>
              <p>No eligible invoices found</p>
              <small>Only invoices with excel_data = "Y" are shown</small>
            </div>
          ) : (
            <table className="mainchiz">
              <thead>
                <tr>
                  <th>Invoice NO</th>
                  <th>Customer</th>
                  <th>Date</th>
                  <th>FBR invoice no</th>
                  <th>Actions</th>
                </tr>
              </thead>
              <tbody>
                {invoices
                  .filter((inv) =>
                    inv.customer
                      ?.toLowerCase()
                      .includes(searchTerm.toLowerCase())
                  )
                  .filter((inv) => isDateInRange(inv.invoice_date))
                  .map((invoice) => (
                    <tr key={invoice.invoice_id}>
                      <td>{invoice.invoice_no}</td>
                      <td>{invoice.customer}</td>
                      <td>
                        {invoice.invoice_date
                          ? (() => {
                              const d = new Date(invoice.invoice_date);
                              const day = String(d.getDate()).padStart(2, "0");
                              const month = d.toLocaleString("en-GB", { month: "short" }); // ✅ Aug
                              const year = d.getFullYear();
                              return `${day}-${month}-${year}`;
                            })()
                          : ""}
                      </td>
                      <td>{invoice.fbr_invoice_no}</td>
                      <td>
                        <button
                          className="print-btn"
                          onClick={() => handlePrint(invoice)}
                          style={{ marginLeft: "8px" }}
                        >
                          🖨️ Print
                        </button>
                      </td>
                  </tr>
                  ))}
              </tbody>
            </table>
          )}
        </div>
      </div>
    </div>
  );
};

export default SendFBRInvoices;