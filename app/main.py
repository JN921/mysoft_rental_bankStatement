"""
银行流水 PDF → Excel 转换 Web 应用
"""

import os
import uuid
import json
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Body
from fastapi.responses import Response, HTMLResponse
from fastapi.staticfiles import StaticFiles
import uvicorn
import urllib.parse

from app.parser import parse_ccb_pdf, convert_to_template_format
from app.converter import write_excel


app = FastAPI(title="银行流水转换工具")

UPLOAD_DIR = os.path.join(os.path.dirname(__file__), "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)


HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>银行流水转换工具</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            display: flex;
            align-items: flex-start;
            justify-content: center;
            padding: 20px;
        }
        .card {
            background: white;
            border-radius: 16px;
            padding: 32px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            max-width: 1200px;
            width: 100%;
            margin-top: 20px;
        }
        .card-narrow {
            max-width: 520px;
            margin-top: 20vh;
        }
        h1 {
            font-size: 22px;
            color: #1a1a2e;
            margin-bottom: 6px;
        }
        .subtitle {
            color: #666;
            font-size: 14px;
            margin-bottom: 24px;
        }
        /* Upload area */
        .upload-area {
            border: 2px dashed #ccc;
            border-radius: 12px;
            padding: 32px 20px;
            text-align: center;
            transition: all 0.3s;
            cursor: pointer;
            margin-bottom: 20px;
        }
        .upload-area:hover, .upload-area.dragover {
            border-color: #667eea;
            background: #f8f9ff;
        }
        .upload-area.has-file {
            border-color: #48bb78;
            background: #f0fff4;
        }
        .upload-icon { font-size: 48px; margin-bottom: 12px; }
        .upload-text { color: #555; font-size: 14px; }
        .upload-text .filename { color: #667eea; font-weight: 600; }
        .hint { font-size: 12px; color: #999; margin-top: 8px; }
        input[type="file"] { display: none; }

        .btn {
            padding: 12px 28px;
            border: none;
            border-radius: 10px;
            font-size: 15px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.3s;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-primary:hover { opacity: 0.9; transform: translateY(-1px); }
        .btn-primary:disabled { opacity: 0.5; cursor: not-allowed; transform: none; }
        .btn-secondary {
            background: #edf2f7;
            color: #4a5568;
        }
        .btn-secondary:hover { background: #e2e8f0; }
        .btn-success {
            background: linear-gradient(135deg, #48bb78 0%, #38a169 100%);
            color: white;
        }
        .btn-success:hover { opacity: 0.9; transform: translateY(-1px); }
        .btn-sm { padding: 6px 14px; font-size: 13px; }

        .status {
            margin-top: 16px;
            padding: 12px;
            border-radius: 8px;
            text-align: center;
            font-size: 14px;
            display: none;
        }
        .status.success { display: block; background: #f0fff4; color: #276749; border: 1px solid #48bb78; }
        .status.error { display: block; background: #fff5f5; color: #9b2c2c; border: 1px solid #fc8181; }
        .status.loading { display: block; background: #ebf8ff; color: #2b6cb0; border: 1px solid #63b3ed; }

        .footer {
            margin-top: 20px;
            text-align: center;
            font-size: 12px;
            color: #aaa;
        }

        /* Preview section */
        .hidden { display: none !important; }

        .summary-bar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 12px 16px;
            background: #f7fafc;
            border-radius: 10px;
            margin-bottom: 16px;
            flex-wrap: wrap;
            gap: 8px;
        }
        .summary-bar .info { font-size: 14px; color: #4a5568; }
        .summary-bar .info strong { color: #1a1a2e; }
        .summary-bar .actions { display: flex; gap: 8px; }

        .tab-bar {
            display: flex;
            gap: 4px;
            margin-bottom: 12px;
            background: #f1f5f9;
            border-radius: 10px;
            padding: 4px;
            width: fit-content;
        }
        .tab-btn {
            padding: 8px 20px;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
            background: transparent;
            color: #64748b;
            transition: all 0.2s;
        }
        .tab-btn.active {
            background: white;
            color: #1a1a2e;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }
        .tab-btn:hover:not(.active) { color: #334155; }

        /* Comparison table */
        .comparison-table { width: 100%; border-collapse: collapse; font-size: 13px; }
        .comparison-table th {
            background: #f8fafc;
            padding: 10px 8px;
            font-weight: 600;
            color: #475569;
            border-bottom: 2px solid #e2e8f0;
            text-align: left;
            position: sticky;
            top: 0;
            z-index: 2;
        }
        .comparison-table th:first-child { width: 50px; min-width: 50px; }
        .comparison-table th:nth-child(2) { width: 100px; min-width: 100px; }
        .comparison-table td {
            padding: 5px 8px;
            border-bottom: 1px solid #f1f5f9;
            color: #334155;
        }
        .comparison-table .group-header {
            background: #f1f5f9;
            font-weight: 600;
            color: #1e293b;
            border-bottom: 2px solid #cbd5e1;
        }
        .comparison-table .group-header td { padding: 8px; font-size: 13px; }
        .comparison-table .group-header .rec-num {
            display: inline-block;
            background: #667eea;
            color: white;
            border-radius: 50%;
            width: 24px;
            height: 24px;
            line-height: 24px;
            text-align: center;
            font-size: 12px;
            margin-right: 8px;
        }
        .comparison-table .field-row td { vertical-align: middle; }
        .comparison-table .field-name {
            color: #64748b;
            font-size: 12px;
        }
        .comparison-table .val-cell {
            font-family: "SF Mono", Monaco, monospace;
            font-size: 12px;
            max-width: 280px;
            overflow: hidden;
            text-overflow: ellipsis;
            white-space: nowrap;
        }
        .comparison-table .val-cell.changed {
            background: #fef3c7;
            border-radius: 4px;
            padding: 2px 6px;
        }
        .comparison-table .val-cell.unchanged {
            color: #94a3b8;
        }
        .comparison-table .val-cell.new {
            background: #dcfce7;
            border-radius: 4px;
            padding: 2px 6px;
            font-weight: 500;
        }
        .comparison-table .change-icon {
            display: inline-block;
            width: 20px;
            text-align: center;
            font-size: 12px;
        }
        .comparison-table .arrow-changed { color: #f59e0b; }
        .comparison-table .arrow-same { color: #94a3b8; }

        .table-wrap {
            overflow-x: auto;
            border-radius: 10px;
            border: 1px solid #e2e8f0;
            max-height: 500px;
            overflow-y: auto;
        }
        .table-wrap table {
            width: 100%;
            border-collapse: collapse;
            font-size: 13px;
            white-space: nowrap;
        }
        .table-wrap thead {
            position: sticky;
            top: 0;
            z-index: 2;
        }
        .table-wrap th {
            background: #f8fafc;
            padding: 10px 8px;
            font-weight: 600;
            color: #475569;
            border-bottom: 2px solid #e2e8f0;
            text-align: left;
            min-width: 80px;
        }
        .table-wrap th:first-child { min-width: 50px; width: 50px; }
        .table-wrap td {
            padding: 6px 8px;
            border-bottom: 1px solid #f1f5f9;
            color: #334155;
            vertical-align: top;
        }
        .table-wrap tr:hover td { background: #f8fafc; }
        .table-wrap .row-idx {
            text-align: center;
            color: #94a3b8;
            font-size: 12px;
        }

        /* Editable cells */
        .editable-cell {
            cursor: text;
            border-radius: 4px;
            padding: 2px 4px;
            min-height: 22px;
        }
        .editable-cell:hover { background: #f1f5f9; }
        .editable-cell:focus {
            outline: 2px solid #667eea;
            outline-offset: -2px;
            background: white;
        }
        .editable-cell.changed {
            background: #fef3c7;
        }

        .compare-badge {
            display: inline-block;
            font-size: 11px;
            padding: 2px 8px;
            border-radius: 4px;
            font-weight: 500;
        }
        .compare-badge.income { background: #dcfce7; color: #166534; }
        .compare-badge.expense { background: #fee2e2; color: #991b1b; }

        /* Raw data styling */
        .raw-row { cursor: default; }
        .raw-amount { font-family: "SF Mono", Monaco, monospace; font-size: 12px; text-align: right; }
        .raw-amount.debit { color: #dc2626; }
        .raw-amount.credit { color: #16a34a; }

        .export-bar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-top: 16px;
            gap: 8px;
            flex-wrap: wrap;
        }
        .export-bar .info { font-size: 13px; color: #64748b; }
    </style>
</head>
<body>
    <div class="card card-narrow" id="uploadPage">
        <h1>📄 银行流水转换工具</h1>
        <p class="subtitle">上传建设银行PDF银行流水，自动转换为Excel导入模板格式</p>

        <form id="uploadForm" enctype="multipart/form-data">
            <div class="upload-area" id="dropZone" onclick="document.getElementById('fileInput').click()">
                <div class="upload-icon">📁</div>
                <div class="upload-text" id="uploadText">
                    点击选择 PDF 文件<br>
                    <span class="hint">支持 中国建设银行 流水 PDF</span>
                </div>
            </div>
            <input type="file" id="fileInput" accept=".pdf" onchange="onFileSelect(event)">

            <button type="submit" class="btn btn-primary" id="submitBtn" disabled style="width:100%">
                🔄 开始解析
            </button>
        </form>

        <div class="status" id="status"></div>
        <div class="footer">仅支持中国建设银行 · 数据仅本地处理</div>
    </div>

    <div class="card hidden" id="previewPage">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
            <h1>📊 数据预览</h1>
            <button class="btn btn-secondary btn-sm" onclick="backToUpload()">← 重新上传</button>
        </div>
        <p class="subtitle" id="previewSubtitle">正在加载...</p>

        <div class="summary-bar">
            <div class="info">
                <strong id="companyName"></strong> · 共 <strong id="rowCount"></strong> 条收款记录
            </div>
        </div>

        <div class="tab-bar" id="tabBar">
            <button class="tab-btn active" data-tab="compare" onclick="switchTab('compare')">🔍 对比视图</button>
            <button class="tab-btn" data-tab="processed" onclick="switchTab('processed')">✏️ 处理后(编辑)</button>
            <button class="tab-btn" data-tab="raw" onclick="switchTab('raw')">📄 处理前</button>
        </div>

        <div id="tableArea">
            <!-- Tables rendered by JS -->
        </div>

        <div class="export-bar">
            <div class="info">💡 点击表格中的单元格可直接编辑数据</div>
            <button class="btn btn-success" id="exportBtn" onclick="exportExcel()">📥 导出 Excel</button>
        </div>
    </div>

    <script>
        // ---- State ----
        let state = {
            company: "",
            rawData: [],
            previewRows: [],
            editedRows: [],
            currentTab: "compare",
        };

        // ---- Upload ----
        const dropZone = document.getElementById("dropZone");
        const fileInput = document.getElementById("fileInput");
        const uploadText = document.getElementById("uploadText");
        const submitBtn = document.getElementById("submitBtn");
        const status = document.getElementById("status");
        const form = document.getElementById("uploadForm");
        let selectedFile = null;

        dropZone.addEventListener("dragover", (e) => { e.preventDefault(); dropZone.classList.add("dragover"); });
        dropZone.addEventListener("dragleave", () => { dropZone.classList.remove("dragover"); });
        dropZone.addEventListener("drop", (e) => {
            e.preventDefault();
            dropZone.classList.remove("dragover");
            if (e.dataTransfer.files.length > 0) {
                fileInput.files = e.dataTransfer.files;
                onFileSelect({ target: fileInput });
            }
        });

        function onFileSelect(e) {
            const f = e.target.files[0];
            if (!f) return;
            if (!f.name.toLowerCase().endsWith(".pdf")) {
                showStatus("请选择PDF格式的文件", "error");
                return;
            }
            selectedFile = f;
            dropZone.classList.add("has-file");
            uploadText.innerHTML = '✅ <span class="filename">' + f.name + '</span><br><span class="hint">' + (f.size / 1024 / 1024).toFixed(1) + " MB</span>";
            submitBtn.disabled = false;
            status.className = "status";
            status.style.display = "none";
        }

        form.addEventListener("submit", async (e) => {
            e.preventDefault();
            if (!selectedFile) return;

            submitBtn.disabled = true;
            submitBtn.textContent = "⏳ 解析中...";
            showStatus("正在解析PDF数据...", "loading");

            const fd = new FormData();
            fd.append("file", selectedFile);

            try {
                const resp = await fetch("/preview", { method: "POST", body: fd });
                if (!resp.ok) {
                    const err = await resp.json();
                    throw new Error(err.detail || "解析失败");
                }
                const data = await resp.json();
                state.company = data.company;
                state.rawData = data.raw_data;
                state.previewRows = data.preview_rows;
                state.editedRows = JSON.parse(JSON.stringify(data.preview_rows)); // deep copy
                showPreview();
            } catch (err) {
                showStatus("❌ " + err.message, "error");
            } finally {
                submitBtn.disabled = false;
                submitBtn.textContent = "🔄 开始解析";
            }
        });

        function showStatus(msg, type) {
            status.textContent = msg;
            status.className = "status " + type;
        }

        // ---- Preview ----
        function showPreview() {
            document.getElementById("uploadPage").classList.add("hidden");
            document.getElementById("previewPage").classList.remove("hidden");
            document.getElementById("previewSubtitle").textContent = "文件解析完成，请核对数据后导出";
            document.getElementById("companyName").textContent = state.company;
            document.getElementById("rowCount").textContent = state.editedRows.length;
            renderTable();
        }

        function backToUpload() {
            document.getElementById("previewPage").classList.add("hidden");
            document.getElementById("uploadPage").classList.remove("hidden");
            status.className = "status";
            status.style.display = "none";
        }

        function switchTab(tab) {
            state.currentTab = tab;
            document.querySelectorAll(".tab-btn").forEach(b => b.classList.toggle("active", b.dataset.tab === tab));
            renderTable();
        }

        function renderTable() {
            const area = document.getElementById("tableArea");
            if (state.currentTab === "compare") {
                area.innerHTML = buildComparisonTable();
            } else if (state.currentTab === "processed") {
                area.innerHTML = buildProcessedTable();
                document.querySelectorAll(".editable-cell").forEach(cell => {
                    cell.addEventListener("blur", onCellEdit);
                });
            } else {
                area.innerHTML = buildRawTable();
            }
        }

        function buildProcessedTable() {
            const rows = state.editedRows;
            if (!rows.length) return "<p style='padding:20px;color:#94a3b8;text-align:center;'>暂无数据</p>";

            let html = `<div class="table-wrap"><table><thead><tr>
                <th>#</th>
                <th>流水号</th>
                <th>备注</th>
                <th>收款方</th>
                <th>收款方银行</th>
                <th>收款账号</th>
                <th>付款方</th>
                <th>付款方银行</th>
                <th>付款账号</th>
                <th>收款时间</th>
                <th>收款金额</th>
            </tr></thead><tbody>`;

            rows.forEach((r, i) => {
                html += `<tr>
                    <td class="row-idx">${i + 1}</td>
                    <td><span class="editable-cell" data-row="${i}" data-field="serial_number">${esc(r.serial_number || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="remark">${esc(r.remark || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payee">${esc(r.payee || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payee_bank">${esc(r.payee_bank || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payee_account">${esc(r.payee_account || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payer">${esc(r.payer || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payer_bank">${esc(r.payer_bank || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payer_account">${esc(r.payer_account || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="payment_date">${esc(r.payment_date || "")}</span></td>
                    <td><span class="editable-cell" data-row="${i}" data-field="amount">${esc(r.amount || "")}</span></td>
                </tr>`;
            });

            html += "</tbody></table></div>";
            return html;
        }

        function buildRawTable() {
            const rows = state.rawData;
            if (!rows.length) return "<p style='padding:20px;color:#94a3b8;text-align:center;'>暂无数据</p>";

            let html = `<div class="table-wrap"><table><thead><tr>
                <th>#</th>
                <th>记账日期</th>
                <th>摘要</th>
                <th>借方金额</th>
                <th>贷方金额</th>
                <th>余额</th>
                <th>对方户名</th>
                <th>对方银行</th>
                <th>交易类型</th>
            </tr></thead><tbody>`;

            rows.forEach((r, i) => {
                const ptype = r.payment_type || "";
                const badge = ptype === "手续费" || ptype === "缴税"
                    ? '<span class="compare-badge expense">' + esc(ptype) + '</span>'
                    : r.credit > 0
                        ? '<span class="compare-badge income">收款</span>'
                        : '<span class="compare-badge expense">支出</span>';
                html += `<tr class="raw-row">
                    <td class="row-idx">${i + 1}</td>
                    <td>${esc(r.date || "")}</td>
                    <td>${esc(r.remark || "")}</td>
                    <td class="raw-amount debit">${r.debit > 0 ? r.debit.toFixed(2) : ""}</td>
                    <td class="raw-amount credit">${r.credit > 0 ? r.credit.toFixed(2) : ""}</td>
                    <td class="raw-amount">${r.balance ? r.balance.toFixed(2) : ""}</td>
                    <td>${esc(r.cp_name || "")}</td>
                    <td>${esc(r.cp_bank || "")}</td>
                    <td>${badge}</td>
                </tr>`;
            });

            html += "</tbody></table></div>";
            return html;
        }

        // ---- Editable cells ----
        function onCellEdit(e) {
            const cell = e.target;
            const rowIdx = parseInt(cell.dataset.row);
            const field = cell.dataset.field;
            const val = cell.textContent.trim();
            state.editedRows[rowIdx][field] = val;
        }

        function esc(s) {
            if (typeof s !== "string") s = String(s || "");
            return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
        }

        // ---- Comparison view ----
        function buildComparisonData() {
            // Find income entries in rawData (they map 1:1 to preview rows)
            const incomeRaw = state.rawData.filter(r => r.credit > 0);
            const comparisons = [];

            state.editedRows.forEach((processed, idx) => {
                const raw = incomeRaw[idx] || {};
                const fields = [
                    {
                        name: "收款方",
                        before: "(新增)",
                        after: processed.payee || "",
                        status: "new",
                    },
                    {
                        name: "收款方银行",
                        before: "(新增)",
                        after: processed.payee_bank || "",
                        status: "new",
                    },
                    {
                        name: "收款账号",
                        before: "(新增)",
                        after: processed.payee_account || "",
                        status: "new",
                    },
                    {
                        name: "付款方",
                        before: raw.cp_name || "",
                        after: processed.payer || "",
                        status: (raw.cp_name || "") !== (processed.payer || "") ? "changed" : "same",
                    },
                    {
                        name: "付款方银行",
                        before: raw.cp_bank || "",
                        after: processed.payer_bank || "",
                        status: (raw.cp_bank || "") !== (processed.payer_bank || "") ? "changed" : "same",
                    },
                    {
                        name: "收款时间",
                        before: raw.date || "",
                        after: processed.payment_date || "",
                        status: (raw.date || "") !== (processed.payment_date || "") ? "changed" : "same",
                    },
                    {
                        name: "收款金额",
                        before: raw.credit ? raw.credit.toFixed(2) : "(新增)",
                        after: processed.amount || "",
                        status: "changed",
                    },
                    {
                        name: "备注",
                        before: raw.remark || "",
                        after: processed.remark || "",
                        status: (raw.remark || "") !== (processed.remark || "") ? "changed" : "same",
                    },
                ];
                comparisons.push({ rowNum: idx + 1, fields });
            });
            return comparisons;
        }

        function buildComparisonTable() {
            const data = buildComparisonData();
            if (!data.length) return '<p style="padding:20px;color:#94a3b8;text-align:center;">暂无数据</p>';

            const arrow = (status) => {
                if (status === "new") return "<span class=\\"change-icon arrow-changed\\">🆕</span>";
                if (status === "changed") return "<span class=\\"change-icon arrow-changed\\">→</span>";
                return "<span class=\\"change-icon arrow-same\\">=</span>";
            };

            const valHtml = (val, status) => {
                const cls = status === "new" ? "new" : status === "changed" ? "changed" : "unchanged";
                return "<span class=\\"val-cell " + cls + "\\">" + esc(val || "") + "</span>";
            };

            let html = '<div class="table-wrap"><table class="comparison-table"><thead><tr>' +
                "<th>#</th><th>字段</th><th>处理前</th><th></th><th>处理后</th>" +
                "</tr></thead><tbody>";

            data.forEach(rec => {
                // Group header
                html += '<tr class="group-header"><td colspan="5">' +
                    '<span class="rec-num">' + rec.rowNum + '</span>' +
                    '记录 #' + rec.rowNum +
                    '</td></tr>';

                rec.fields.forEach(f => {
                    html += '<tr class="field-row">' +
                        '<td></td>' +
                        '<td class="field-name">' + esc(f.name) + '</td>' +
                        '<td>' + valHtml(f.before, f.status === "new" ? "" : f.status) + '</td>' +
                        '<td style="width:24px;text-align:center">' + arrow(f.status) + '</td>' +
                        '<td>' + valHtml(f.after, f.status) + '</td>' +
                        '</tr>';
                });
            });

            html += "</tbody></table></div>";
            return html;
        }

        // ---- Export ----
        async function exportExcel() {
            const btn = document.getElementById("exportBtn");
            btn.disabled = true;
            btn.textContent = "⏳ 生成中...";

            try {
                const resp = await fetch("/export", {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({
                        rows: state.editedRows,
                        company: state.company,
                    }),
                });

                if (!resp.ok) {
                    const err = await resp.json();
                    throw new Error(err.detail || "导出失败");
                }

                const blob = await resp.blob();
                const url = URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = url;
                a.download = "银行流水转换结果.xlsx";
                a.click();
                URL.revokeObjectURL(url);

                // Show success briefly
                const origText = btn.textContent;
                btn.textContent = "✅ 导出成功";
                setTimeout(() => { btn.textContent = origText; }, 2000);
            } catch (err) {
                alert("导出失败: " + err.message);
            } finally {
                btn.disabled = false;
            }
        }
    </script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
async def index():
    return HTML_TEMPLATE


@app.post("/preview")
async def preview(file: UploadFile = File(...)):
    """上传PDF并解析，返回预览数据（含原始数据和转换后数据）"""
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "请上传PDF格式的文件")

    file_id = str(uuid.uuid4())
    pdf_path = os.path.join(UPLOAD_DIR, f"{file_id}.pdf")

    try:
        content = await file.read()
        with open(pdf_path, "wb") as f:
            f.write(content)

        # 解析PDF
        company, transactions = parse_ccb_pdf(pdf_path)
        preview_rows = convert_to_template_format(company, transactions)

        # 原始数据（处理前）
        raw_data = []
        for txn in transactions:
            raw_data.append({
                "date": txn["date"],
                "remark": txn["remark"],
                "debit": txn.get("debit", 0),
                "credit": txn.get("credit", 0),
                "balance": txn.get("balance", 0),
                "cp_name": txn.get("cp_name", ""),
                "cp_bank": txn.get("cp_bank", ""),
                "payment_type": txn.get("payment_type", ""),
                "serno": txn.get("serno", ""),
            })

        return {
            "company": company,
            "raw_data": raw_data,
            "preview_rows": preview_rows,
        }

    except Exception as e:
        raise HTTPException(500, f"解析失败: {str(e)}")

    finally:
        if os.path.exists(pdf_path):
            os.remove(pdf_path)


@app.post("/export")
async def export(data: dict = Body(...)):
    """接收调整后的数据，生成Excel文件并下载"""
    rows = data.get("rows", [])
    company = data.get("company", "天津临港产业园发展有限公司")

    file_id = str(uuid.uuid4())
    xlsx_path = os.path.join(UPLOAD_DIR, f"{file_id}.xlsx")

    try:
        write_excel(xlsx_path, rows, company)

        with open(xlsx_path, "rb") as f:
            file_bytes = f.read()

        return Response(
            content=file_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{urllib.parse.quote("银行流水转换结果.xlsx")}"'},
        )

    finally:
        if os.path.exists(xlsx_path):
            os.remove(xlsx_path)


if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8000)
