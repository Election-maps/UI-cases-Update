/**
 * Excel Import / Export & Smart UI Case Schema Helper (powered by SheetJS).
 */
const ExcelEngine = (() => {
  const STANDARD_COLUMNS = [
    "Sl.No",
    "Sub-Division",
    "Police Station",
    "Cr.No",
    "Reg. Date",
    "Sections of Law",
    "Complainant / Accused",
    "IO Name & Rank",
    "Status",
    "Pending Reason",
    "Target Date",
    "Latest Remarks",
    "Last Updated"
  ];

  const HEADER_HINT_REGEX = /\b(sl|s\.?no|ps|police\s*station|station|sub.?div|circle|cr\.?\s*no|crime|fir|date|section|ipc|bns|io|officer|status|stage|pending|reason|remark|accused|complainant)\b/i;

  function pad2(n) {
    return String(n).padStart(2, "0");
  }

  function formatDateValue(val) {
    if (val instanceof Date && !isNaN(val.getTime())) {
      return `${pad2(val.getDate())}-${pad2(val.getMonth() + 1)}-${val.getFullYear()}`;
    }
    return val;
  }

  function formatTimestampNow() {
    const d = new Date();
    return `${pad2(d.getDate())}-${pad2(d.getMonth() + 1)}-${d.getFullYear()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }

  function normalizeCell(val) {
    if (val === null || val === undefined) return "";
    if (val instanceof Date) return formatDateValue(val);
    return String(val).trim();
  }

  /**
   * Parses common date strings (DD-MM-YYYY, DD/MM/YYYY, YYYY-MM-DD) into a Date.
   */
  function parseFlexibleDate(str) {
    if (!str) return null;
    if (str instanceof Date && !isNaN(str.getTime())) return str;
    const s = String(str).trim();
    if (!s) return null;

    // YYYY-MM-DD
    let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (m) {
      const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      return isNaN(d.getTime()) ? null : d;
    }

    // DD-MM-YYYY or DD/MM/YYYY
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
    if (m) {
      let year = Number(m[3]);
      if (year < 100) year += 2000;
      const day = Number(m[1]);
      const month = Number(m[2]);
      if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        const d = new Date(year, month - 1, day);
        return isNaN(d.getTime()) ? null : d;
      }
    }

    const parsed = new Date(s);
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  function getAgeMonths(dateStr) {
    const d = parseFlexibleDate(dateStr);
    if (!d) return null;
    const diffMs = Date.now() - d.getTime();
    if (diffMs < 0) return 0;
    return diffMs / (1000 * 60 * 60 * 24 * 30.4375);
  }

  /**
   * Detects the actual header row in a 2D array (skips banner/title rows).
   */
  function detectHeaderRowIndex(aoa) {
    let bestIdx = 0;
    let bestScore = -1;
    const limit = Math.min(aoa.length, 12);

    for (let i = 0; i < limit; i++) {
      const row = aoa[i] || [];
      const nonEmpty = row.filter((c) => normalizeCell(c) !== "");
      if (nonEmpty.length < 2) continue;

      let hintMatches = 0;
      for (const cell of nonEmpty) {
        if (HEADER_HINT_REGEX.test(String(cell))) hintMatches++;
      }
      const score = nonEmpty.length + hintMatches * 3;
      if (score > bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return bestIdx;
  }

  function readWorkbookFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: "array", cellDates: true });
          resolve(workbook);
        } catch (err) {
          reject(err);
        }
      };
      reader.onerror = () => reject(new Error("Failed to read file"));
      reader.readAsArrayBuffer(file);
    });
  }

  function parseWorksheet(workbook, sheetName) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) return { columns: [], rows: [] };

    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
    if (!aoa || aoa.length === 0) return { columns: [], rows: [] };

    const headerIdx = detectHeaderRowIndex(aoa);
    const rawHeaders = aoa[headerIdx] || [];

    // Trim trailing empty header cells
    let lastColIdx = rawHeaders.length - 1;
    while (lastColIdx >= 0 && normalizeCell(rawHeaders[lastColIdx]) === "") {
      lastColIdx--;
    }
    if (lastColIdx < 0) return { columns: [], rows: [] };

    const columns = [];
    const seen = new Map();
    for (let c = 0; c <= lastColIdx; c++) {
      let name = normalizeCell(rawHeaders[c]) || `Column_${c + 1}`;
      if (seen.has(name)) {
        const count = seen.get(name) + 1;
        seen.set(name, count);
        name = `${name} (${count})`;
      } else {
        seen.set(name, 1);
      }
      columns.push(name);
    }

    const rows = [];
    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const rawRow = aoa[r] || [];
      const obj = {};
      let hasData = false;
      for (let c = 0; c < columns.length; c++) {
        const val = normalizeCell(rawRow[c]);
        obj[columns[c]] = val;
        if (val !== "") hasData = true;
      }
      if (hasData) {
        rows.push(obj);
      }
    }

    return { columns, rows };
  }

  /**
   * Maps arbitrary Excel column names to UI Case semantic roles.
   */
  function detectFieldMap(columns) {
    const find = (patterns) => {
      for (const p of patterns) {
        const match = columns.find((col) => p.test(col));
        if (match) return match;
      }
      return "";
    };

    return {
      ps: find([/^police\s*station$/i, /^ps$/i, /station/i, /unit/i]),
      crNo: find([/^cr\.?\s*no$/i, /crime\s*no/i, /fir\s*no/i, /^cr$/i, /case\s*no/i]),
      date: find([/reg.*date/i, /fir.*date/i, /date.*reg/i, /reported/i, /date/i]),
      sections: find([/section/i, /ipc|bns/i, /law/i, /offence|offense/i, /head/i]),
      io: find([/^io\b/i, /investigating/i, /officer/i, /incharge/i]),
      status: find([/^status$/i, /stage/i, /case\s*status/i, /disposal/i, /progress/i]),
      pendingReason: find([/pending\s*reason/i, /reason/i, /action\s*to\s*be/i]),
      remarks: find([/latest\s*remark/i, /remark/i, /action\s*taken/i, /note/i, /update/i]),
      updatedAt: find([/last\s*updated/i, /updated\s*at/i, /updated\s*on/i])
    };
  }

  function classifyStatus(statusText) {
    const s = String(statusText || "").trim().toLowerCase();
    if (!s) return "pending";
    if (/(charge\s*sheet|\bcs\b|final\s*report|referred|disposed|closed|convicted|acquitted|compounded|transferred|\bfr\b|\bui\s*completed\b)/i.test(s)) {
      return "disposed";
    }
    if (/(pending|under\s*inv|\bui\b|awaiting|fsl|rfsl|arrest|sanction|investigation|pme|cdr|trace)/i.test(s)) {
      return "pending";
    }
    return "neutral";
  }

  function exportToExcel({ fileName, sheetName, columns, rows, fieldMap, includeSummary }) {
    const wb = XLSX.utils.book_new();
    const exportRows = rows.map((r) => {
      const obj = {};
      for (const col of columns) {
        obj[col] = r.data[col] ?? "";
      }
      return obj;
    });

    const ws = XLSX.utils.json_to_sheet(exportRows, { header: columns });
    ws["!cols"] = columns.map((col) => {
      let maxLen = col.length + 2;
      for (let i = 0; i < Math.min(exportRows.length, 300); i++) {
        const len = String(exportRows[i][col] || "").length;
        if (len > maxLen) maxLen = len;
      }
      return { wch: Math.min(Math.max(maxLen + 2, 12), 46) };
    });
    XLSX.utils.book_append_sheet(wb, ws, (sheetName || "UI Cases").slice(0, 31));

    if (includeSummary && rows.length > 0) {
      const summaryData = buildSummarySheetRows(rows, fieldMap);
      const summaryWs = XLSX.utils.aoa_to_sheet(summaryData);
      summaryWs["!cols"] = [{ wch: 32 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
      XLSX.utils.book_append_sheet(wb, summaryWs, "Summary");
    }

    XLSX.writeFile(wb, fileName);
  }

  function buildSummarySheetRows(rows, fieldMap) {
    const out = [
      ["UI CASES SUMMARY REPORT", "", "", ""],
      ["Generated At", formatTimestampNow(), "", ""],
      ["Total Cases", rows.length, "", ""],
      [],
      ["STATUS BREAKDOWN", "Count", "", ""]
    ];

    const statusCounts = new Map();
    for (const r of rows) {
      const st = (fieldMap.status && r.data[fieldMap.status]) || "(Blank / Unassigned)";
      statusCounts.set(st, (statusCounts.get(st) || 0) + 1);
    }
    for (const [st, cnt] of [...statusCounts.entries()].sort((a, b) => b[1] - a[1])) {
      out.push([st, cnt, "", ""]);
    }

    if (fieldMap.ps) {
      out.push([], ["POLICE STATION WISE BREAKDOWN", "Total", "Pending / UI", "Disposed / CS"]);
      const psMap = new Map();
      for (const r of rows) {
        const ps = r.data[fieldMap.ps] || "(Unspecified)";
        if (!psMap.has(ps)) psMap.set(ps, { total: 0, pending: 0, disposed: 0 });
        const entry = psMap.get(ps);
        entry.total++;
        const st = fieldMap.status ? r.data[fieldMap.status] : "";
        const kind = classifyStatus(st);
        if (kind === "disposed") entry.disposed++;
        else entry.pending++;
      }
      for (const [ps, stats] of [...psMap.entries()].sort((a, b) => b[1].total - a[1].total)) {
        out.push([ps, stats.total, stats.pending, stats.disposed]);
      }
    }

    return out;
  }

  function exportToCSV({ fileName, columns, rows }) {
    const escapeCSV = (val) => {
      const s = String(val ?? "");
      if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
      return s;
    };
    const lines = [columns.map(escapeCSV).join(",")];
    for (const r of rows) {
      lines.push(columns.map((c) => escapeCSV(r.data[c])).join(","));
    }
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function downloadBlankTemplate() {
    const wb = XLSX.utils.book_new();
    const sampleRow = {
      "Sl.No": "1",
      "Sub-Division": "Srikakulam",
      "Police Station": "Srikakulam I Town PS",
      "Cr.No": "142/2025",
      "Reg. Date": "14-04-2025",
      "Sections of Law": "U/s 303(2) BNS",
      "Complainant / Accused": "Ramesh Kumar / Unknown",
      "IO Name & Rank": "SI K. Srinivas Rao",
      "Status": "Under Investigation",
      "Pending Reason": "Awaiting CCTV & CDR analysis",
      "Target Date": "15-01-2027",
      "Latest Remarks": "CDR requisition sent to technical cell",
      "Last Updated": ""
    };
    const ws = XLSX.utils.json_to_sheet([sampleRow], { header: STANDARD_COLUMNS });
    ws["!cols"] = STANDARD_COLUMNS.map((c) => ({ wch: Math.max(c.length + 5, 16) }));
    XLSX.utils.book_append_sheet(wb, ws, "UI Cases");
    XLSX.writeFile(wb, "UI_Cases_Template.xlsx");
  }

  function getDemoDataset() {
    const columns = [...STANDARD_COLUMNS];
    const sampleData = [
      {
        "Sl.No": "1", "Sub-Division": "Srikakulam", "Police Station": "Srikakulam I Town PS",
        "Cr.No": "118/2025", "Reg. Date": "12-03-2025", "Sections of Law": "U/s 303(2) BNS",
        "Complainant / Accused": "P. Venkata Rao / A1-Suresh", "IO Name & Rank": "SI M. Ravi Kumar",
        "Status": "Pending - FSL / RFSL Report", "Pending Reason": "RFSL Fingerprint report awaited",
        "Target Date": "20-01-2027", "Latest Remarks": "Reminder sent to RFSL Visakhapatnam", "Last Updated": ""
      },
      {
        "Sl.No": "2", "Sub-Division": "Srikakulam", "Police Station": "Srikakulam II Town PS",
        "Cr.No": "85/2025", "Reg. Date": "04-02-2025", "Sections of Law": "U/s 118(1), 351(2) BNS",
        "Complainant / Accused": "K. Lakshmi / A1-Nagesh", "IO Name & Rank": "SI T. Prasad",
        "Status": "Pending - PME / Medical Report", "Pending Reason": "Wound certificate pending from RIMS",
        "Target Date": "10-01-2027", "Latest Remarks": "Hospital memo issued", "Last Updated": ""
      },
      {
        "Sl.No": "3", "Sub-Division": "Tekkali", "Police Station": "Tekkali PS",
        "Cr.No": "204/2025", "Reg. Date": "19-07-2025", "Sections of Law": "U/s 318(4) BNS",
        "Complainant / Accused": "B. Satyanarayana / A1-Kiran", "IO Name & Rank": "CI G. Appala Naidu",
        "Status": "Pending - Arrest of Accused", "Pending Reason": "A1 absconding, NBW/lookout active",
        "Target Date": "30-01-2027", "Latest Remarks": "Special team sent to Visakhapatnam", "Last Updated": ""
      },
      {
        "Sl.No": "4", "Sub-Division": "Palakonda", "Police Station": "Palakonda PS",
        "Cr.No": "64/2026", "Reg. Date": "18-08-2026", "Sections of Law": "U/s 281, 125(a) BNS",
        "Complainant / Accused": "S. Narayana / Driver Unknown", "IO Name & Rank": "ASI V. Ramana",
        "Status": "Under Investigation", "Pending Reason": "MVI inspection report awaited",
        "Target Date": "12-01-2027", "Latest Remarks": "Scene observation & panchanama completed", "Last Updated": ""
      },
      {
        "Sl.No": "5", "Sub-Division": "Kasibugga", "Police Station": "Palasa Kasibugga PS",
        "Cr.No": "91/2026", "Reg. Date": "22-09-2026", "Sections of Law": "U/s 85 BNS & 3,4 DP Act",
        "Complainant / Accused": "D. Swapna / A1-Raju & 2 others", "IO Name & Rank": "SI P. Madhavi",
        "Status": "Charge Sheet Filed", "Pending Reason": "Nil",
        "Target Date": "25-12-2026", "Latest Remarks": "CS filed before JFCM Palasa", "Last Updated": ""
      },
      {
        "Sl.No": "6", "Sub-Division": "Srikakulam", "Police Station": "Amadalavalasa PS",
        "Cr.No": "153/2024", "Reg. Date": "10-11-2024", "Sections of Law": "U/s 305 BNS",
        "Complainant / Accused": "G. Trinadh / Unknown", "IO Name & Rank": "SI R. Jagadeesh",
        "Status": "Pending - CDR / Technical", "Pending Reason": "Tower dump analysis in progress",
        "Target Date": "18-01-2027", "Latest Remarks": "IMEI tracking ongoing", "Last Updated": ""
      }
    ];
    return {
      fileName: "Sample_UI_Cases_2026.xlsx",
      sheetName: "UI Cases",
      columns,
      rows: sampleData
    };
  }

  return {
    STANDARD_COLUMNS,
    readWorkbookFile,
    parseWorksheet,
    detectFieldMap,
    classifyStatus,
    getAgeMonths,
    formatTimestampNow,
    exportToExcel,
    exportToCSV,
    downloadBlankTemplate,
    getDemoDataset
  };
})();
