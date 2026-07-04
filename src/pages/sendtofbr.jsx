import React, { useState, useEffect } from "react";
import { useNavigate } from "react-router-dom";
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import QRCode from 'qrcode'; // Make sure you have this library installed
import "../style/sendtofbr.css";
import ExcelJS from "exceljs";


const SendToFBR = () => {
  const [invoices, setInvoices] = useState([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");
  const [isSending, setIsSending] = useState(false);
  const [isExporting, setIsExporting] = useState(false); // New state for export loading
  const [selectedInvoices, setSelectedInvoices] = useState([]);

  const navigate = useNavigate();

  useEffect(() => {
    fetchInvoicesFromAPI();
  }, []);

  const fetchInvoicesFromAPI = async () => {
    try {
      const res = await fetch("http://84.16.235.111:2066/api/invoices-master", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ p_operation: 1 }),
      });
      const data = await res.json();
      const invoicesArray = data?.data || data || [];
      const filtered = invoicesArray.filter(
        (inv) =>
          inv.excel_data?.toUpperCase() === "N" &&
          inv.fbr_invoice_no &&
          inv.fbr_invoice_no.trim() !== ""
      );

      setInvoices(filtered);
    } catch (error) {
      console.error("Failed to fetch invoices:", error);
    }
  };

  const toggleInvoiceSelection = (invoiceId) => {
    setSelectedInvoices((prev) =>
      prev.includes(invoiceId)
        ? prev.filter((id) => id !== invoiceId)
        : [...prev, invoiceId]
    );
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
            invoice.company_province,
            invoice.customer_province,
            "Sale Invoice",
            invoice.invoice_no,
            invoice.invoice_date ? new Date(invoice.invoice_date).toLocaleDateString("en-CA") : "N/A",
            item.hs_code,
            "Services",
            item.st_rate,
            Number(item.qty || 0),
            invoice.unit_of_measure,
            Number(item.exclusive_tax || 0),
            Number(item.inclusive_tax || 0),
            "",
            "",
            "",
            Number(item.total_amount || 0),
            "",
           "ICTO TABLE I",
            "46",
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
      const salesTax = Number(item.inclusive_tax || 0);
      const totalInclTax = Number(
        item.item_total_amount || exclusiveTax + salesTax
      );
      return `
        <tr>
          <td>${index + 1}</td>
          <td class="text-left">${item.product_name || "N/A"}</td>
          <td> ${qty}</td>
          <td>${item.hs_code}</td>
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

            .title h4 {
              margin-bottom:-10% ;
              text-decoration: none;
              font-size:140%;
              font-weight: bold;
            }
            .top-bar {
              display: flex;
              justify-content: space-between;
              margin: 10px 0 4px 0;
              font-size: 13px;
              font-weight: bold;
            }
            .top-bar-right {
              text-align: right;
            }
            
            /* PO/DO Box Styles */
            .po-do-box {
              border: 1px solid #000;
              margin: 10px 0 15px 0;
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
              padding: 10px 12px;
              text-align: center;
              position: relative;
              font-size: 13px;
            }
            .po-do-item strong {
              font-weight: bold;
              margin-right: 4px;
            }
            /* Vertical separator lines between items */
            .po-do-item:not(:last-child)::after {
              content: "";
              position: absolute;
              right: 0;
              top: 15%;
              height: 70%;
              width: 1px;
              background-color: #000;
              border-right: 1.5px solid #000;
            }
            
            table {
              width: 100%;
              border-collapse: collapse;
            }
            .details-table {
              margin-bottom: 12px;
            }
            .details-table th,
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
            .qr-code-section {
              margin-top: 20px;
              display: flex;
              justify-content: space-between;
              align-items: center;
            }
            .photo-section {
              flex: 1;
              text-align: left;
            }
            .photo-section img {
              width: 100px;
              height: 100px;
              object-fit: cover;
              border: 1px solid #ccc;
            }
            .qrcode-container {
              flex: 1;
              text-align: right;
            }
            .signature-section {
              margin-top: 20px;
              display: flex;
              justify-content: space-between;
            }
            .signature-box {
              text-align: center;
              width: 45%;
            }
            .signature-line {
              border-top: 1px solid #000;
              margin-top: 40px;
              width: 100%;
            }
          </style>
        </head>
        <body>
          <br>
          <div class="header">
            <br>
            <br>
            <br>
            <br>
            <br>
            <br>
            <br>
            <div class="logo">
              <h2></h2>
              <h4></h4>
              <h2></h2>
              <h4></h4>
              <h2></h2>
              <h4></h4>
            </div>
            <div class="title">
              <h4>Sales Tax Invoice</h4>
            </div>
          </div>

          <div class="top-bar">
            <div>
              Date: ${new Date(invoice.invoice_date).toLocaleDateString("en-GB", {
                day: "2-digit",
                month: "short",
                year: "numeric",
              }).replace(/ /g, "-")}
            </div>
            <div class="top-bar-right">
              <div>Invoice #: ${invoice.invoice_no}</div>
              <div>FBR Invoice #: ${fbrInvoiceNo || "N/A"}</div>
            </div>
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
              <td><strong>Supplier</strong></td>
              <td>Frontline Engineering (Private) Limited.</td>
              <td><strong>Buyer</strong></td>
              <td>${invoice.customer || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>Address</strong></td>
              <td>137/b, Block C Nawab Town Raiwind Road, Lahore</td>
              <td><strong>Address</strong></td>
              <td>${invoice.customer_address || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>NTN</strong></td>
              <td>B331241</td>
              <td><strong>NTN</strong></td>
              <td>${invoice.customer_ntn || "N/A"}</td>
            </tr>
            <tr>
              <td><strong>ST.REG</strong></td>
              <td>3277876323347</td>
              <td><strong>ST.REG</strong></td>
              <td>${invoice.customer_stn || "N/A"}</td>
            </tr>
          </table>

          <table class="main-table">
            <thead>
              <tr>
                <th rowspan="2">Sr#</th>
                <th rowspan="2">Item Description</th>
                <th rowspan="2">Qty</th>
                <th rowspan="2">HS Code</th>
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
                    <td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>
                  </tr>`
                )
                .join("")}

              <tr>
                <td colspan="6" style="text-align:right;"><strong>Total:</strong></td>
                <td><strong>${totalAmount.toLocaleString()}</strong></td>
                <td>&nbsp;</td>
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
            <div class="photo-section">
              <!-- Replace the src with your actual photo URL or path -->
              <img src="fbr_logo.jpg" 
                   alt="Company Logo/Photo" 
                   onerror="this.style.display='none'">
            </div>
            <div class="qrcode-container">
              <div id="qrcode"></div>
            </div>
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







  const filteredInvoices = invoices
    .filter((inv) =>
      inv.customer?.toLowerCase().includes(searchTerm.toLowerCase())
    )
    .filter((inv) => {
      const invoiceDate = inv.invoice_date ? new Date(inv.invoice_date) : null;
      const start = startDate ? new Date(startDate) : null;
      const end = endDate ? new Date(endDate) : null;
      
      if (!start && !end) {
        return true; 
      }
      if (start && end) {
        return invoiceDate >= start && invoiceDate <= end;
      }
      if (start) {
        return invoiceDate >= start;
      }
      if (end) {
        return invoiceDate <= end;
      }
      return true;
    });

  return (
    <div className="invoice-page">
      <div className="invoice-card">
        <div className="invoice-header">
          <h2>Send Invoices to FBR</h2>
        </div>

        <div className="filters">
          <input
            name="search"
            type="text"
            placeholder="🔍 Search invoices..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          <input
            name="startDate"
            type="date"
            value={startDate}
            onChange={(e) => setStartDate(e.target.value)}
          />
          <input
            name="endDate"
            type="date"
            value={endDate}
            onChange={(e) => setEndDate(e.target.value)}
          />
          <button onClick={handleExportToExcel} className="export-button" disabled={isExporting}>
            {isExporting ? "⏳ Exporting..." : "📊 Export to Excel"}
          </button>
        </div>

        <div className="invoice-table">
          {filteredInvoices.length === 0 ? (
            <div className="no-invoices">
              <div className="icon">📄</div>
              <p>No eligible invoices found</p>
              <small>Only invoices with excel_data = "N" are shown</small>
            </div>
          ) : (
            <table className="mainchiz">
              <thead>
                <tr>
                  <th>Invoice No</th>
                  <th>Customer</th>
                  <th>Date</th>
                  <th>FBR invoice no</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filteredInvoices.map((invoice) => (
                  <tr key={invoice.invoice_id}>
                    <td>{invoice.invoice_no}</td>
                    <td>{invoice.customer}</td>
                    <td>
                      {invoice.invoice_date
                        ? (() => {
                            const d = new Date(invoice.invoice_date);
                            const day = String(d.getDate()).padStart(2, "0");
                            const month = d.toLocaleString("en-US", { month: "short" }); // ✅ full month name
                            const year = d.getFullYear();
                            return `${day}-${month}-${year}`;
                          })()
                        : "N/A"}
                    </td>
                    <td>{invoice.fbr_invoice_no}</td>
                    <td>
                      <button onClick={() => handlePrint(invoice)}>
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

export default SendToFBR;