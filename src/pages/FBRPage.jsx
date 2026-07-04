import React, { useEffect, useState } from "react";
import * as XLSX from "xlsx";
import { ToastContainer, toast } from "react-toastify";
import "react-toastify/dist/ReactToastify.css";
import "../style/fbrnew.css";
import { saveAs } from "file-saver";
import ExcelJS from "exceljs";

const FBRPage = () => {
    const [invoices, setInvoices] = useState([]);
    const [statusFilter, setStatusFilter] = useState("");
    const [selectedInvoices, setSelectedInvoices] = useState([]);
    const [loading, setLoading] = useState(false);

    const [invoiceStats, setInvoiceStats] = useState({
        total_invoices: 0,
        total_amount: 0,
        total_tax: 0,
    });

    const [permissions, setPermissions] = useState({
        exc_all_inv_app: false,
        exc_all_inv_del: false,
    });

    const fetchInvoiceStats = async (selectedInvoices = []) => {
        try {
            const response = await fetch("http://84.16.235.111:2066/api/excel-invoices-count", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    p_operation: 1,
                    p_invoice_list: selectedInvoices,
                }),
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

    useEffect(() => {
        fetchInvoices();
        fetchInvoiceStats();

        const storedPermissions = sessionStorage.getItem("userRolePermissions");
        if (storedPermissions) {
            try {
                const parsedPermissions = JSON.parse(storedPermissions);
                const canApprove = parsedPermissions.exc_all_inv_app === true;
                setPermissions({
                    exc_all_inv_app: canApprove,
                    exc_all_inv_del: parsedPermissions.exc_all_inv_del === true,
                });
                setStatusFilter(canApprove ? "" : "CREATED");
            } catch (e) {
                console.error("Failed to parse permissions from sessionStorage", e);
            }
        }
    }, []);

    useEffect(() => {
        fetchInvoiceStats(selectedInvoices);
    }, [selectedInvoices]);

    const fetchInvoices = async () => {
        try {
            const response = await fetch("http://84.16.235.111:2066/api/invoices-master", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ p_operation: 1 }),
            });

            const resJson = await response.json();
            const data = Array.isArray(resJson) ? resJson : resJson.data;

            if (response.ok && Array.isArray(data)) {
                const excelInvoices = data.filter(
                    (inv) => inv.excel_data === "Y" && (inv.fbr_invoice_no === null || inv.fbr_invoice_no === "")
                );
                setInvoices(excelInvoices);
            } else {
                console.error("Invalid response from backend:", resJson);
            }
        } catch (err) {
            console.error("Error fetching invoices:", err);
        }
    };

    const toggleInvoiceSelection = (invoiceId) => {
        const idStr = invoiceId.toString();
        setSelectedInvoices((prev) =>
            prev.includes(idStr) ? prev.filter((id) => id !== idStr) : [...prev, idStr]
        );
    };

    const allSelected = invoices.length > 0 && invoices.every((inv) => selectedInvoices.includes(inv.invoice_id.toString()));

    const toggleSelectAll = () => {
        if (allSelected) {
            setSelectedInvoices([]);
        } else {
            const allIds = invoices.map((inv) => inv.invoice_id.toString());
            setSelectedInvoices(allIds);
        }
    };

    const handleApprove = async () => {
        if (selectedInvoices.length === 0) {
            toast.warn("⚠️ Please select at least one invoice to approve.");
            return;
        }

        setLoading(true);

        try {
            const successfulApprovals = [];
            const failedApprovals = [];

            for (const id of selectedInvoices) {
                try {
                    const response = await fetch("http://84.16.235.111:2066/api/status-invoices", {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify({ p_operation: 1, p_id: id }),
                    });

                    if (response.ok) {
                        successfulApprovals.push(id);
                    } else {
                        const errJson = await response.json();
                        failedApprovals.push({ id, message: errJson.message || 'Unknown error' });
                    }
                } catch (err) {
                    failedApprovals.push({ id, message: err.message });
                }
            }

            setInvoices((prev) =>
                prev.map((inv) =>
                    successfulApprovals.includes(inv.invoice_id.toString())
                        ? { ...inv, status: "APPROVED" }
                        : inv
                )
            );
            setSelectedInvoices([]);

            if (successfulApprovals.length > 0) {
                toast.success(`✅ ${successfulApprovals.length} invoice(s) approved successfully!`);
            }
            if (failedApprovals.length > 0) {
                failedApprovals.forEach(fail => {
                    toast.error(`❌ Invoice ID ${fail.id} failed to approve: ${fail.message}`);
                });
            }

            await fetchInvoices();
            await fetchInvoiceStats();

        } catch (err) {
            toast.error("❌ An unexpected error occurred during approval: " + err.message);
        } finally {
            setLoading(false);
        }
    };

    const handleBulkDelete = async () => {
        if (selectedInvoices.length === 0) {
            toast.warn("⚠️ Please select at least one invoice to delete.");
            return;
        }

        setLoading(true);

        if (window.confirm("Are you sure you want to delete the selected invoices? This action cannot be undone.")) {
            try {
                for (const id of selectedInvoices) {
                    await fetch("http://84.16.235.111:2066/api/invoices", {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify({
                            p_operation: 3,
                            p_id: id,
                        }),
                    });
                }

                toast.success("🗑️ Selected invoices deleted successfully!");
                setInvoices((prev) =>
                    prev.filter((inv) => !selectedInvoices.includes(inv.invoice_id.toString()))
                );
                setSelectedInvoices([]);
                await fetchInvoiceStats();
            } catch (err) {
                toast.error("❌ Failed to delete invoices: " + err.message);
            } finally {
                setLoading(false);
            }
        } else {
            setLoading(false);
        }
    };

   const handleImport = async (e) => {
        setLoading(true);

        const file = e.target.files[0];
        if (!file) {
            setLoading(false);
            return;
        }

        const createdBy = sessionStorage.getItem("loggedInUsername") || "Unknown User";

        const reader = new FileReader();
        reader.onload = async (event) => {
            try {
                const data = new Uint8Array(event.target.result);
                const workbook = XLSX.read(data, { type: "array" });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];

                const normalizeKeys = (row) => {
                    const newRow = {};
                    Object.keys(row).forEach((key) => {
                        newRow[key.trim()] = row[key];
                    });
                    return newRow;
                };

                const jsonData = XLSX.utils
                    .sheet_to_json(sheet, {
                        defval: "",
                        range: 1,
                    })
                    .map(normalizeKeys);

                if (!jsonData.length) {
                    toast.error("❌ Excel file is empty!");
                    setLoading(false);
                    return;
                }

                const groupedInvoices = {};
                jsonData.forEach((row) => {
                    const invoiceNum = row["InvoiceNumber"]?.toString().trim() || "UNKNOWN";
                    const buyerName = row["Name (Buyers)"]?.toString().trim() || "Unknown Buyer";
                    const groupKey = `${invoiceNum}||${buyerName}`;

                    if (!groupedInvoices[groupKey]) {
                        groupedInvoices[groupKey] = [];
                    }
                    groupedInvoices[groupKey].push(row);
                });

                const successMessages = [];
                const errorMessages = [];
                const newInvoices = [];

                for (const groupKey in groupedInvoices) {
                    const invoiceRows = groupedInvoices[groupKey];
                    const firstRow = invoiceRows[0];

                    const invoice_no = firstRow["InvoiceNumber"]?.toString().trim() || "UNKNOWN";
                    const document_type = firstRow["Type (Buyers)"]?.toString().trim();
                    const customerName = firstRow["Name (Buyers)"] || "Unknown Buyer";
                    const customerAddress = firstRow["Destination of Supply (Optional)"] || "Unknown Address";
                    const company_address = firstRow["Sale Organization (Province of Supplier)"] || "Unknown Address";

                    const sellerName = firstRow["Seller Name"] || "My Company";
                    const sellerNTN = firstRow["Seller NTN"] || "123456789";

                    let customerNTN = "";
                    for (const key in firstRow) {
                        if (key.trim().toLowerCase() === "registration no (buyers)") {
                            customerNTN = firstRow[key];
                            break;
                        }
                    }

                    const rawDate = firstRow["Date"] || firstRow["Invoice Date"];
                    let invoice_date = "";
                    if (rawDate instanceof Date) {
                        invoice_date = rawDate.toISOString().split("T")[0];
                    } else if (!isNaN(rawDate)) {
                        const excelEpoch = new Date(Date.UTC(1899, 11, 30));
                        invoice_date = new Date(excelEpoch.getTime() + rawDate * 86400000)
                            .toISOString()
                            .split("T")[0];
                    } else if (!isNaN(Date.parse(rawDate))) {
                        invoice_date = new Date(rawDate).toISOString().split("T")[0];
                    } else {
                        invoice_date = new Date().toISOString().split("T")[0];
                    }

                    const items = invoiceRows.map((row) => {
                        const quantity = Number(row["Quantity"]) || 0;
                        const valueOfSales = Number(row["Value of Sales (Excl. Tax)"]) || 0;
                        const rate = Number(row["Rate (Req)"]) || 0;

                        return {
                            product_name: row["Name"] || "",
                            hs_code: `${String(row["HS Code Description"] || "").trim().replace(/^'/, "")}`,
                            qty: quantity,
                            st_rate: rate,
                            total_amount:
                                (Number(row["Sales Tax / FED in ST Mode"]) || 0) +
                                (Number(row["Value of Sales (Excl. Tax)"]) || 0),
                            exclusive_tax: valueOfSales,
                            inclusive_tax: Number(row["Sales Tax / FED in ST Mode"])
                                ? Number(Number(row["Sales Tax / FED in ST Mode"]).toFixed(2))
                                : 0,
                            unit_of_measure: row["UOM"] || "",
                            fbr_sale_type: row["Sale Type (Req)"] || "",
                            fbr_rate: row["Rate (Req)"] || "",
                            fbr_extra_tax: Number(row["Extra Tax"]) || 0,
                            fbr_further_tax: Number(row["Further Tax"]) || 0,
                            fbr_sro_no: row["Scenario Id"] || "",
                            fbr_item_sro_no: row["Item S No"] || "",
                            fbr_invoice_ref_no: row["SRO No / Schedule No"] || "",
                            fbr_reasons: row["Reason"] || "",
                            fbr_reason_remarks: row["Reason Remark"] || "",
                            fbr_product_descp: row["Reason Remark"] || "",
                            fbr_validation_details: row["Validation Details"] || "",
                        };
                    });

                    const exclusive_tax = items.reduce((sum, item) => sum + Number(item.exclusive_tax || 0), 0);
                    const inclusive_tax = items.reduce((sum, item) => sum + Number(item.inclusive_tax || 0), 0);
                    const totalAmount = exclusive_tax + inclusive_tax;

                    const body = {
                        p_operation: 2,
                        p_customer: customerName,
                        p_invoice_date: invoice_date,
                        p_sub_total: exclusive_tax,
                        p_sales_tax: inclusive_tax,
                        p_federal_excise_duty: 0,
                        p_total_amount: totalAmount,
                        p_mandatory_field_complete: 1,
                        p_tax_rate_validate: 1,
                        p_fbr_format_compliant: 1,
                        p_invoice_no: invoice_no,
                        p_company_name: sellerName,
                        p_company_ntn: sellerNTN,
                        p_customer_name: customerName,
                        p_customer_address: customerAddress,
                        p_customer_ntn: customerNTN,
                        p_company_address: company_address,
                        p_excel_data: "Y",
                        p_items: items,
                        p_document_type: document_type,
                        p_created_by: createdBy,
                    };

                    const response = await fetch("http://84.16.235.111:2066/api/invoices", {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify(body),
                    });

                    if (response.ok) {
                        const resJson = await response.json();
                        successMessages.push(`✅ Invoice #${invoice_no} (${customerName}) imported successfully.`);
                        newInvoices.push({
                            invoice_id: resJson.invoice_id || Math.random(),
                            invoice_no: invoice_no,
                            customer: customerName,
                            invoice_date: invoice_date,
                            sub_total: exclusive_tax,
                            sales_tax: inclusive_tax,
                            total_amount: totalAmount,
                            status: "CREATED",
                            excel_data: "Y",
                        });
                    } else {
                        const errJson = await response.json();
                        errorMessages.push(`❌ Invoice #${invoice_no} failed: ${errJson.details || errJson.message || 'Unknown error'}`);
                    }
                }

                if (successMessages.length > 0) {
                    toast.success(`🎉 ${successMessages.length} invoice(s) imported successfully!`);
                }
                if (errorMessages.length > 0) {
                    errorMessages.forEach(msg => toast.error(msg));
                }

            } catch (err) {
                toast.error("❌ An unexpected error occurred during import: " + err.message);
            } finally {
                setLoading(false);
                // Delay the page reload to give time for toast messages to be read
                setTimeout(() => {
                    window.location.reload();
                }, 5000); // 5-second delay
            }
        };
        reader.readAsArrayBuffer(file);
    };

    const handleExport = async () => {
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet("Invoices");

        worksheet.addRow([
            "Particulars of Buyers", "", "",
            "Particulars of Suppliers", "", "", "",
            "Documents", "", "", "", "", "",
            "Calculation", "", "", "", "", "", "", "", "", "",
            "Exemption, Zero & Reduce Rated Reference", "",
            "Other", ""
        ]);

        worksheet.mergeCells("A1:C1");
        worksheet.mergeCells("D1:G1");
        worksheet.mergeCells("H1:L1");
        worksheet.mergeCells("M1:V1");
        worksheet.mergeCells("W1:X1");
        worksheet.mergeCells("Y1:Z1");

        const groupHeaderRow = worksheet.getRow(1);
        groupHeaderRow.height = 15;

        groupHeaderRow.eachCell((cell) => {
            cell.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FF6600" }
            };
            cell.font = {
                bold: true,
                color: { argb: "ffffffff" }
            };
            cell.alignment = { vertical: "middle", horizontal: "center" };
            cell.border = {
                top: { style: "thin" },
                left: { style: "thin" },
                bottom: { style: "thin" },
                right: { style: "thin" },
            };
        });

        const headers = [
            "Registration No (Buyers)", "Name (Buyers)", "Type (Buyers)", "Seller Name", "Seller NTN",
            "Sale Organization (Province of Supplier)", "Destination of Supply (Optional)", "InvoiceType", "InvoiceNumber",
            "Date", "HS Code Description", "Sale Type (Req)", "Rate (Req)", "Quantity", "UOM",
            "Value of Sales (Excl. Tax)", "Sales Tax / FED in ST Mode", "Fixed/Notified/Retail Value", "Extra Tax",
            "Further Tax", "Total Sales Value (PFAD only)", "ST Withheld at Source", "SRO No / Schedule No",
            "Item S No", "Scenario Id", "Reason", "Product Name", "Validation Details"
        ];

        worksheet.addRow(headers);
        headers.forEach((_, index) => {
            const cell = worksheet.getRow(2).getCell(index + 1);
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF0070C0' }
            };
            cell.font = {
                bold: true,
                color: { argb: 'FFFFFFFF' }
            };
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.border = {
                top: { style: 'thin' },
                left: { style: 'thin' },
                bottom: { style: 'thin' },
                right: { style: 'thin' },
            };
        });

        const buyerTypeOptions = ["Registered", "Unregistered", "Unregistered Distributor", "Retail Consumer"];
        const provinceOptions = ["AZAD JAMMU AND KASHMIR", "BALOCHISTAN", "Capital Territory", "GILGIT BALTISTAN", "KHYBER PAKHTUNKHWA", "PUNJAB",
            "SINDH", "FATA/PATA"
        ];
        const invoiceTypeOptions = ["Sale Invoice", "Credit Note", "Debit Note", "STWH"];
        const uomOptions = [
            "MT", "Bill of lading", "SET", "NO", "1000 kWh", "KWH", "40KG", "Liter", "SqY", "Bag",
            "KG", "MMBTU", "Meter", "Carat", "Cubic Metre", "Dozen", "Gram", "Gallon", "Kilogram", "Pound",
            "Timber Logs", "Packs", "Pair", "Square Foot", "Square Metre", "Thousand Unit", "Mega Watt", "Foot", "Barrels",
            "Numbers, pieces, units"
        ];
        const rateOptions = ["15%", "18%"];
        const SALETYPEOptions = ["Goods at standard rate (default)"];
        const RESONPEOptions = [
            "Cancellation of supply",
            "Return of goods",
            "Change in nature of supply",
            "Change in value of supply",
            "Change in amount of tax",
            "Others",
            "Adjustment given to Steel Melters"
        ];
        const sroOptions = ["985(I)/2013", "S.R.O. 1190(I)/2019", "S.R.O. 159(I)/2020", "S.R.O. 445(I)/2021", "S.R.O. 504(I)/2021", "S.R.O. 854(I)/2022", "S.R.O. 1290(I)/2022", "S.R.O. 27(I)/2023", "S.R.O. 104(I)/2023"];
        const sectionOptions = ["Zero Rated Supply", "Exempted Supply", "Reduced Rated Supply"];

        const scenario = ["1", "2"]; // Example scenarios, you might need to fetch these from an API.
        const hsCodeOptions = ["12345", "67890"]; // Example HS Codes, you might need to fetch these from an API.


        for (let i = 3; i <= 1000; i++) {
            worksheet.getCell(`C${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${buyerTypeOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`F${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${provinceOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`G${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${provinceOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`H${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${invoiceTypeOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`O${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${uomOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`M${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${rateOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`L${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${SALETYPEOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`Z${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${RESONPEOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`W${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${sroOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`Y${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${scenario.join(",")}"`],
                showDropDown: true
            };
             worksheet.getCell(`X${i}`).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [`"${sectionOptions.join(",")}"`],
                showDropDown: true
            };
            worksheet.getCell(`K${i}`).numFmt = "@";
            worksheet.getCell(`M${i}`).numFmt = "@";
        }


        worksheet.columns = headers.map(() => ({ width: 25 }));
        worksheet.views = [{ state: 'frozen', ySplit: 2 }];

        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });
        saveAs(blob, "Sales_Invoice_Template.xlsx");
    };


    const handleDelete = async (invoiceId) => {
        if (window.confirm("Are you sure you want to delete this invoice? This action cannot be undone.")) {
            setLoading(true);
            try {
                const response = await fetch("http://84.16.235.111:2066/api/invoices", {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({
                        p_operation: 3,
                        p_id: invoiceId,
                    }),
                });

                if (response.ok) {
                    setInvoices((prev) => prev.filter((inv) => inv.invoice_id !== invoiceId));
                    toast.success("🗑️ Invoice deleted successfully!");
                    await fetchInvoiceStats();
                } else {
                    const error = await response.json();
                    toast.error("❌ Failed to delete: " + (error.message || JSON.stringify(error)));
                }
            } catch (err) {
                toast.error("❌ Delete error: " + err.message);
            } finally {
                setLoading(false);
            }
        }
    };

    return (
        <div className="fbr-invoice-page">
            {loading && (
                <div className="loader-container">
                    <div className="loader">
                        <span></span>
                        <span></span>
                        <span></span>
                    </div>
                    <p>Processing invoices, please wait...</p>
                </div>
            )}
            <div className={`fbr-invoice-card ${loading ? "loading-overlay" : ""}`}>
                <div className="fbr-invoice-header">
                    <h2>All Imported Invoices</h2>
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
                <div className="fbr-filters">
                    <button className="fbr-export-btn" onClick={handleExport}>📤 Export</button>
                    <label className="fbr-import-btn">
                        📥 Import
                        <input type="file" accept=".xls,.xlsx,.xlsm" onChange={handleImport} />
                    </label>
                    {permissions.exc_all_inv_app && (
                        <button className="fbr-approved-btn" onClick={handleApprove}>✅ Approved</button>
                    )}
                    {permissions.exc_all_inv_del && (
                        <button className="fbr-delete-btn" onClick={handleBulkDelete}>🗑️ Delete </button>
                    )}
                    <select
                        value={statusFilter}
                        onChange={(e) => setStatusFilter(e.target.value)}
                        className="fbr-status-filter"
                    >
                        <option value="">🔍 All Status</option>
                        <option value="CREATED">📝 CREATED</option>
                        {permissions.exc_all_inv_app && (
                            <option value="APPROVED">✅ APPROVED</option>
                        )}
                    </select>
                </div>
                <div className="fbr-invoice-table">
                    <div className="fbr-table-header">
                        <span>Invoice No</span>
                        <span>Customer</span>
                        <span>Date</span>
                        <span>Exclusive Tax</span>
                        <span>Sales Tax</span>
                        <span>Status</span>
                        <span className="fbr-actions-header">
                            <input
                                type="checkbox"
                                checked={allSelected}
                                onChange={toggleSelectAll}
                                className="select-all-checkbox"
                            />
                            Actions
                        </span>
                    </div>
                    {invoices.filter((inv) =>
                        statusFilter === "" || (inv.status || "Pending").toLowerCase() === statusFilter.toLowerCase()
                    ).length > 0 ? (
                        invoices
                            .filter((inv) =>
                                statusFilter === "" || (inv.status || "Pending").toLowerCase() === statusFilter.toLowerCase()
                            )
                            .map((invoice) => (
                                <div className="fbr-table-row" key={invoice.invoice_id}>
                                    <span>{invoice.invoice_no}</span>
                                    <span>{invoice.customer}</span>
                                    <span>
                                        {invoice.invoice_date
                                            ? (() => {
                                                const d = new Date(invoice.invoice_date);
                                                const day = String(d.getDate()).padStart(2, "0");
                                                const month = d.toLocaleString("en-GB", { month: "short" });
                                                const year = d.getFullYear();
                                                return `${day}-${month}-${year}`;
                                            })()
                                            : "N/A"}
                                    </span>
                                    <span>{Number(invoice.sub_total).toLocaleString()}</span>
                                    <span>{Number(invoice.sales_tax).toLocaleString()}</span>
                                    <span>{invoice.status || "Pending"}</span>
                                    <span className="fbr-actions">
                                        <button
                                            className="print-btn"
                                            onClick={() => handleDelete(invoice.invoice_id)}
                                            title="Delete Invoice"
                                        >
                                            🗑️
                                        </button>
                                        <input
                                            type="checkbox"
                                            checked={selectedInvoices.includes(invoice.invoice_id.toString())}
                                            onChange={() => toggleInvoiceSelection(invoice.invoice_id)}
                                        />
                                    </span>
                                </div>
                            ))
                    ) : (
                        <div className="fbr-no-invoices">
                            <div className="icon">📄</div>
                            <p>No invoices found</p>
                            <small>Import your first invoice to get started.</small>
                        </div>
                    )}
                </div>
            </div>
            <ToastContainer position="top-right" autoClose={3000} hideProgressBar={false} />
        </div>
    );
};

export default FBRPage;