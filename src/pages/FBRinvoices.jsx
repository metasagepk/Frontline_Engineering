import React, { useEffect, useState } from "react";
import { useNavigate, useLocation } from "react-router-dom";
import { ToastContainer, toast } from "react-toastify";
import "react-toastify/dist/ReactToastify.css";
import "../style/ApprovedFBR.css";

// Import xlsx and file-saver for Excel export
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";

const ApprovedFBR = () => {
  const [invoices, setInvoices] = useState([]);
  const [filteredInvoices, setFilteredInvoices] = useState([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");

  const [isSending, setIsSending] = useState(false);
  const [selectedInvoices, setSelectedInvoices] = useState([]);
  const [invoiceStats, setInvoiceStats] = useState({
    total_invoices: 0,
    total_amount: 0,
    total_tax: 0,
  });

  // State for user permissions
  const [permissions, setPermissions] = useState({});

  const navigate = useNavigate();
  const location = useLocation();

  // Load permissions from sessionStorage on component mount
  useEffect(() => {
    const storedPermissions = sessionStorage.getItem("userRolePermissions");
    if (storedPermissions) {
      try {
        setPermissions(JSON.parse(storedPermissions));
      } catch (e) {
        console.error("Failed to parse permissions from sessionStorage", e);
      }
    }
  }, []);

  const fetchInvoices = async () => {
    try {
      const response = await fetch("http://84.16.235.111:2066/api/invoices-master", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({ p_operation: 1 }),
      });

      const data = await response.json();
      if (Array.isArray(data.data)) {
        setInvoices(data.data);
        setFilteredInvoices(data.data);
      } else {
        console.error("Unexpected response format:", data);
      }
    } catch (error) {
      console.error("Error fetching invoices:", error);
    }
  };

  useEffect(() => {
    fetchInvoices();
    fetchInvoiceStats();
  }, [location.state?.refresh]);

  useEffect(() => {
    let filtered = invoices;

    // Filter only invoices that are APPROVED and have excel_data === "N"
    filtered = filtered.filter(
      (inv) =>
        inv.status?.toUpperCase() === "APPROVED" &&
        inv.excel_data?.toUpperCase() === "N" &&
        !inv.fbr_invoice_no // exclude invoices already sent to FBR
    );

    // Apply search filter
    if (searchTerm.trim() !== "") {
      const term = searchTerm.toLowerCase();
      filtered = filtered.filter(
        (inv) =>
          inv.customer?.toLowerCase().includes(term) ||
          inv.invoice_id?.toString().includes(term)
      );
    }

    // Apply date filter
    if (startDate && endDate) {
      filtered = filtered.filter((inv) => {
        const invDate = new Date(inv.invoice_date).toISOString().split("T")[0];
        return invDate >= startDate && invDate <= endDate;
      });
    } else if (startDate) {
      filtered = filtered.filter((inv) => {
        const invDate = new Date(inv.invoice_date).toISOString().split("T")[0];
        return invDate >= startDate;
      });
    } else if (endDate) {
      filtered = filtered.filter((inv) => {
        const invDate = new Date(inv.invoice_date).toISOString().split("T")[0];
        return invDate <= endDate;
      });
    }

    setFilteredInvoices(filtered);
  }, [searchTerm, startDate, endDate, invoices]);

  const toggleInvoiceSelection = (invoiceId) => {
    setSelectedInvoices((prev) =>
      prev.includes(invoiceId)
        ? prev.filter((id) => id !== invoiceId)
        : [...prev, invoiceId]
    );
  };

  const toggleSelectAllInvoices = () => {
    if (selectedInvoices.length === filteredInvoices.length) {
      setSelectedInvoices([]);
    } else {
      setSelectedInvoices(filteredInvoices.map((invoice) => invoice.invoice_id));
    }
  };
    
  const fetchInvoiceStats = async () => {
    try {
      const response = await fetch("http://84.16.235.111:2066/api/invoices-new-count", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ p_operation: 1 }),
      });
      const result = await response.json();
      if (result.status === "success") {
        setInvoiceStats({
          total_invoices: result.data.total_invoices,
          total_amount: result.data.total_amount,
          total_tax: result.data.total_tax,
        });
      } else {
        console.error("Failed to fetch invoice stats", result.message);
      }
    } catch (error) {
      console.error("Error fetching invoice stats:", error);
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
            <td style="text-align: center;">${index + 1}</td>
            <td class="text-left">${item.product_name || "N/A"}</td>
            <td style="text-align: center;">${qty}</td>
            <td style="text-align: center;">${item.unit_of_measure || "KGS"}</td>
            <td style="text-align: right;">${unitPrice.toLocaleString()}</td>
            <td style="text-align: right;">${exclusiveTax.toLocaleString()}</td>
            <td style="text-align: center;">${item.st_rate || "N/A"}%</td>
            <td style="text-align: right;">${salesTax.toLocaleString()}</td>
            <td style="text-align: right;">${totalInclTax.toLocaleString()}</td>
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
              font-size: 18px;
            }
            .title h4 {
              margin: 2px 0;
              text-decoration: underline;
              font-size: 14px;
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
            .details-table th {
              font-weight: bold;
              border: 1px solid #000;
              padding: 4px 6px;
              font-size: 12px;
              text-align: left;
              background-color: #f5f5f5;
            }
            .details-table td {
              border: 1px solid #000;
              padding: 4px 6px;
              font-size: 12px;
              text-align: left;
            }
            .details-table td:nth-child(2n-1) {
              font-weight: bold;
              background-color: #f9f9f9;
            }
            .main-table {
              margin-top: 10px;
            }
            .main-table th,
            .main-table td {
              border: 1px solid #000;
              padding: 6px;
              font-size: 11px;
            }
            .main-table th {
              background-color: #f5f5f5;
              font-weight: bold;
            }
            .main-table .blank-row td {
              border-top: none;
              border-bottom: none;
              border-left: 1px solid #000;
              border-right: 1px solid #000;
              height: 30px;
            }
            .text-left {
              text-align: left !important;
            }
            .footer {
              margin-top: 20px;
              font-size: 13px;
              font-weight: bold;
              border-top: 1px solid #000;
              padding-top: 12px;
            }
            .footer-note {
              margin-top: 15px;
              font-style: italic;
              font-size: 11px;
              text-align: center;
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
              <th width="25%">Supplier</th>
              <td width="25%">Frontline Engineering (Private) Limited.</td>
              <th width="25%">Buyer</th>
              <td width="25%">${invoice.customer || "N/A"}</td>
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
                <th rowspan="2" width="5%">Sr#</th>
                <th rowspan="2" width="30%">Item Description</th>
                <th rowspan="2" width="8%">Qty</th>
                <th rowspan="2" width="8%">Unit</th>
                <th rowspan="2" width="10%">Rate</th>
                <th rowspan="2" width="12%">Value Exclusive</th>
                <th colspan="2" width="12%">Sales Tax</th>
                <th rowspan="2" width="12%">Value Incl. Tax</th>
              </tr>
              <tr>
                <th width="5%">%</th>
                <th width="7%">Amount</th>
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

              <tr style="background-color: #f5f5f5; font-weight: bold;">
                <td colspan="5" style="text-align:right;"><strong>Total:</strong></td>
                <td style="text-align:right;"><strong>${totalAmount.toLocaleString()}</strong></td>
                <td></td>
                <td style="text-align:right;"><strong>${Number(invoice.sales_tax).toLocaleString()}</strong></td>
                <td style="text-align:right;"><strong>${Number(invoice.total_amount).toLocaleString()}</strong></td>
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











  

const handleSendToFBR = async () => {
  if (selectedInvoices.length === 0) {
    toast.warning("⚠️ Please select at least one invoice to send.");
    return;
  }

  setIsSending(true);

  try {
    const masterRes = await fetch("http://84.16.235.111:2066/api/invoices-master", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ p_operation: 1 }),
    });
    const masterDataRes = await masterRes.json();
    const masterData = Array.isArray(masterDataRes.data) ? masterDataRes.data : [];
    if (masterData.length === 0) throw new Error("No invoice master data found.");

    const detailsRes = await fetch("http://84.16.235.111:2066/api/invoices-items", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ p_operation: 1 }),
    });
    const detailsDataRes = await detailsRes.json();
    const detailsData = Array.isArray(detailsDataRes.data) ? detailsDataRes.data : [];
    if (detailsData.length === 0) throw new Error("No invoice details data found.");

    const detailsByInvoiceId = detailsData.reduce((acc, item) => {
      if (!acc[item.invoice_id]) acc[item.invoice_id] = [];
      acc[item.invoice_id].push(item);
      return acc;
    }, {});

    const requests = selectedInvoices.map(async (invoiceId) => {
      const invoice = masterData.find(inv => inv.invoice_id === invoiceId);
      if (!invoice) return null;

      if (invoice.fbr_invoice_no && invoice.fbr_invoice_no.trim() !== "") {
        return {
          invoiceId,
          success: false,
          response: { error: "Duplicate invoice: Already sent to FBR." }
        };
      }


              await fetch("http://84.16.235.111:2066/api/fbr-invoice", {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({
    p_id: invoiceId,
    response: "PENDING"
  }),
});


      let buyerNTN = invoice.buyerNTNCNIC || invoice.customer_ntn || "";
      let buyerRegistrationType = "Unregistered";

      if (buyerNTN && buyerNTN.trim() !== "") {
        buyerRegistrationType = "Registered";
      }

      const invoiceItems = detailsByInvoiceId[invoiceId] || [];

      const itemsPayload = invoiceItems.map(it => {
        const rateValue = parseFloat(it.st_rate);
        const exclusiveTax = parseFloat(it.exclusive_tax) || 0;
        const inclusiveTax = parseFloat(it.inclusive_tax) || 0;

        return {
          hsCode: it.hs_code,
          productDescription: it.product_name,
          rate: `${it.st_rate}%`,
          uoM: it.unit_of_measure,
          quantity: it.qty,
          totalValues: (exclusiveTax + inclusiveTax).toFixed(2),
          valueSalesExcludingST: exclusiveTax,
          fixedNotifiedValueOrRetailPrice: 0,
          salesTaxApplicable: inclusiveTax,
          salesTaxWithheldAtSource: 0,
          extraTax: "",
          furtherTax: 0,
          sroScheduleNo: "",
          fedPayable: 0,
          discount: 0,
          saleType: "Goods at standard rate (default)",
          sroItemSerialNo: it.fbr_item_sro_no,
        };
      });

      const payload = {
        invoiceType: "Sale Invoice",
        invoiceDate: new Date(invoice.invoice_date).toLocaleDateString("en-CA"),
        sellerNTNCNIC: "B331241",
        sellerBusinessName: "FRONTLINE ENGINEERING (PRIVATE) LIMITED",
        sellerAddress: invoice.company_address,
        sellerProvince: invoice.company_province,
        buyerNTNCNIC: buyerNTN
          ? buyerNTN.replace(/-/g, "").length === 13
            ? buyerNTN.replace(/-/g, "") // CNIC → 13 digits
            : buyerNTN.replace(/-/g, "").substring(0, 7) // NTN → first 7 digits
          : "",
        buyerBusinessName: invoice.customer || "Unknown",
        buyerProvince: invoice.customer_province,
        buyerAddress: "",
        buyerRegistrationType: invoice.document_type,
        invoiceRefNo: invoice.invoice_no,
scenarioId: invoice.document_type === "Registered" ? "SN001" : "SN002",
        items: itemsPayload,
      };

      console.log("Sending Payload to FBR for Invoice:", invoiceId);
      console.log(JSON.stringify(payload, null, 2));

      try {
        const res = await fetch(
          "https://gw.fbr.gov.pk/di_data/v1/di/postinvoicedata",
          {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              Authorization: `Bearer 63498f81-823c-3c51-bde1-1de7694eca27`,
            },
            body: JSON.stringify(payload),
          }
        );

        const result = await res.json();

        // 🔹 Show FULL FBR response in alert (toast)
        toast.info(
          "📩 Full FBR Response:\n\n" + JSON.stringify(result, null, 2),
          {
            autoClose: false,
            style: { whiteSpace: "pre-wrap", maxWidth: "700px" },
          }
        );

        const fbrInvoiceNo =
          result?.fbrInvoiceNumber ||
          result?.InvoiceNumber ||
          result?.invoiceNumber ||
          result?.response?.InvoiceNumber ||
          result?.response?.fbrInvoiceNumber ||
          result?.response?.invoiceNumber;

        if (res.ok && fbrInvoiceNo) {
          await fetch("http://84.16.235.111:2066/api/fbr-invoice", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ p_id: invoiceId, response: fbrInvoiceNo }),
          });
        }

        return { invoiceId, success: res.ok, response: result };
      } catch (error) {
        return { invoiceId, success: false, response: { error: error.message } };
      }
    });

    const results = await Promise.all(requests);
    const successCount = results.filter(r => r?.success).length;
    const failedCount = results.filter(r => !r?.success).length;

    if (successCount > 0) {
      toast.success(`✅ ${successCount} invoice(s) sent to FBR.`);
    }
    if (failedCount > 0) {
      const failedMessages = results
        .filter(r => !r?.success)
        .map(r => {
          const id = r.invoiceId;
          const error = r.response?.error || JSON.stringify(r.response);
          return `Invoice #${id} failed: ${error}`;
        })
        .join("\n\n");

      toast.error(`❌ ${failedCount} invoice(s) failed to send:\n\n${failedMessages}`, {
        autoClose: false,
        style: { whiteSpace: "pre-wrap", maxWidth: "700px" },
      });
    }
  } catch (error) {
    console.error("Error in batch sending:", error);
    toast.error("❌ Error during sending invoices:\n\n" + error.message);
  } finally {
    setIsSending(false);
    setSelectedInvoices([]);
    fetchInvoices();
  }
};






  const handleExportToExcel = () => {
    if (filteredInvoices.length === 0) {
      toast.info("No invoices to export. Please apply filters or check for data.");
      return;
    }

    const headers = [
      "Invoice No",
      "Customer",
      "Date",
      "Total Amount",
      "Sales Tax",
      "Status",
      "Customer NTN",
      "Customer STN",
      "Sale Type",
      "FBR Reference",
    ];

    const dataToExport = filteredInvoices.map((invoice) => {
      return [
        invoice.invoice_no,
        invoice.customer || "N/A",
        new Date(invoice.invoice_date).toLocaleDateString(),
        Number(invoice.total_amount || 0),
        Number(invoice.sales_tax || 0),
        invoice.status || "Pending",
        invoice.customer_ntn || "N/A",
        invoice.customer_stn || "N/A",
        invoice.sale_type || "N/A",
        invoice.fbr_invoice_no || "Not Sent",
      ];
    });

    // Create a new worksheet and add the headers and data
    const ws = XLSX.utils.aoa_to_sheet([headers, ...dataToExport]);

    // Create a new workbook and append the worksheet
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Approved Invoices");

    // Write the workbook to a binary string and then save the file
    const excelBuffer = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const data = new Blob([excelBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(data, "Approved_Invoices_Report.xlsx");
    toast.success("✅ Invoices exported to Excel successfully!");
  };

  return (
    <div className="invoice-page">
      <div className="invoice-card">
        <div className="invoice-header">
          <h2>Approved Invoices</h2>
        </div>

        <div className="filters">
          <input
            type="text"
            placeholder="🔍 Search invoices..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          <input
            type="date"
            value={startDate}
            onChange={(e) => setStartDate(e.target.value)}
            placeholder="Start Date"
          />
          <input
            type="date"
            value={endDate}
            onChange={(e) => setEndDate(e.target.value)}
            placeholder="End Date"
          />
        </div>
            <div className="invoice-stats">
          <div className="stat-box">
            <span className="label">Total Invoices</span>
            <span className="value">{invoiceStats.total_invoices}</span>
          </div>
          <div className="stat-box">
            <span className="label">Total Amount</span>
            <span className="value green">
              {Number(invoiceStats.total_amount).toLocaleString()}
            </span>
          </div>
          <div className="stat-box">
            <span className="label">Total Tax</span>
            <span className="value orange">
              {Number(invoiceStats.total_tax).toLocaleString()}
            </span>
          </div>
        </div>
        
        <div className="action-buttons">
            <button
              className="export-btn"
              onClick={handleSendToFBR}
              disabled={isSending}
            >
              {isSending ? "Sending..." : "🚀 Send to FBR"}
            </button>
          {permissions.export_to_excel_button && (

            <button
              className="export-btn"
              onClick={handleExportToExcel}
              disabled={filteredInvoices.length === 0}
            >
              📊 Export to Excel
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
              {permissions.send_to_fbr_m_button && (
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
              )}
              Actions
            </span>
          </div>

          {filteredInvoices.length > 0 ? (
            filteredInvoices.map((invoice) => (
              <div className="table-row" key={invoice.invoice_id}>
                <span>{invoice.invoice_no}</span>
                <span>{invoice.customer || "N/A"}</span>
                <span>
                  {invoice.invoice_date
                    ? (() => {
                        const d = new Date(invoice.invoice_date);
                        const day = d.toLocaleDateString("en-GB", { day: "2-digit" });
                        const month = d.toLocaleDateString("en-GB", { month: "short" });
                        const year = d.toLocaleDateString("en-GB", { year: "numeric" });
                        return `${day}-${month}-${year}`;
                      })()
                    : "N/A"}
                </span>
                <span>{Number(invoice.sub_total || 0).toLocaleString()}</span>
                <span>{Number(invoice.sales_tax || 0).toLocaleString()}</span>
                <span>{invoice.status || "Pending"}</span>
                <span className="actions" style={{ display: "flex", gap: "6px" }}>
                  {permissions.send_to_fbr_m_button && (
                    <input
                      type="checkbox"
                      checked={selectedInvoices.includes(invoice.invoice_id)}
                      onChange={() => toggleInvoiceSelection(invoice.invoice_id)}
                    />
                  )}
                  <button onClick={() => handlePrint(invoice)} className="print-btn">
                    🖨️
                  </button>
                </span>
              </div>
            ))
          ) : (
            <div className="no-invoices">
              <div className="icon">📄</div>
              <p>No invoices found</p>
              <small>Create your first invoice to get started</small>
            </div>
          )}
        </div>
      </div>
      <ToastContainer position="top-right" autoClose={3000} hideProgressBar={false} />
    </div>
  );
};

export default ApprovedFBR;