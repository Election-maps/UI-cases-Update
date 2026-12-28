/**
 * Excel Import / Export & Smart UI Case Schema Helper (powered by SheetJS).
 */
const ExcelEngine = (() => {
  const STANDARD_COLUMNS = [
    "S.No",
    "Police Station",
    "FIR NO",
    "ACTS & SEC",
    "FIR DT",
    "Year",
    "Crime Head",
    "Act Type",
    "Gravity Type",
    "Old Reason for UI",
    "Reason for UI",
    "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)",
    "Any Remarks (PR No. CC No, Refered C. No)",
    "Merge PS Names"
  ];

  const HEADER_HINT_REGEX = /\b(s\.?no|sl|ps|police\s*station|station|fir|cr\.?\s*no|crime|acts|sec|dt|date|year|head|act|gravity|reason|disposal|fsl|rfsl|rel|remark|merge)\b/i;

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

  function normalizeToDDMMYYYY(val) {
    if (val === null || val === undefined) return "";
    if (val instanceof Date && !isNaN(val.getTime())) {
      return formatDateValue(val);
    }
    const s = String(val).trim();
    if (!s) return "";

    let day, month, year;
    let m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
    if (m) {
      day = Number(m[1]);
      month = Number(m[2]);
      year = Number(m[3]);
    } else {
      m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
      if (!m) return null;
      year = Number(m[1]);
      month = Number(m[2]);
      day = Number(m[3]);
    }

    if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) {
      return null;
    }
    const d = new Date(year, month - 1, day);
    if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) {
      return null;
    }
    return `${pad2(day)}-${pad2(month)}-${year}`;
  }

  function importNormalizeExcelDate(val) {
    const strict = normalizeToDDMMYYYY(val);
    if (strict !== null) return strict;
    const s = String(val || "").trim();
    // Handle SheetJS m/d/yy text format (e.g. 2/28/16, 7/20/19)
    const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2})$/);
    if (m) {
      let month = Number(m[1]);
      let day = Number(m[2]);
      const year = 2000 + Number(m[3]);
      if (month > 12 && day <= 12) {
        const tmp = month;
        month = day;
        day = tmp;
      }
      const d = new Date(year, month - 1, day);
      if (d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day) {
        return `${pad2(day)}-${pad2(month)}-${year}`;
      }
    }
    return s;
  }

  function toISODate(val) {
    const norm = normalizeToDDMMYYYY(val);
    if (!norm) return "";
    const [dd, mm, yyyy] = norm.split("-");
    return `${yyyy}-${mm}-${dd}`;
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

  function readWorkbookBuffer(arrayBuffer) {
    const data = new Uint8Array(arrayBuffer);
    return XLSX.read(data, { type: "array", cellDates: true });
  }

  function readWorkbookFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          resolve(readWorkbookBuffer(e.target.result));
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

    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: true });
    if (!aoa || aoa.length === 0) return { columns: [], rows: [] };

    const headerIdx = detectHeaderRowIndex(aoa);
    const rawHeaders = aoa[headerIdx] || [];

    // Trim trailing empty header cells
    let lastColIdx = rawHeaders.length - 1;
    while (lastColIdx >= 0 && normalizeCell(rawHeaders[lastColIdx]) === "") {
      lastColIdx--;
    }
    if (lastColIdx < 0) return { columns: [], rows: [] };

    let columns = [];
    const seen = new Map();
    const validColIndices = [];
    for (let c = 0; c <= lastColIdx; c++) {
      let name = normalizeCell(rawHeaders[c]).replace(/\s+/g, " ") || `Column_${c + 1}`;
      if (/^last\s*(updated|udate)$/i.test(name)) continue;
      if (seen.has(name)) {
        const count = seen.get(name) + 1;
        seen.set(name, count);
        name = `${name} (${count})`;
      } else {
        seen.set(name, 1);
      }
      columns.push(name);
      validColIndices.push(c);
    }

    const fm = detectFieldMap(columns);
    const rows = [];
    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const rawRow = aoa[r] || [];
      const obj = {};
      let hasData = false;
      for (let i = 0; i < columns.length; i++) {
        const c = validColIndices[i];
        let val = normalizeCell(rawRow[c]);
        if ((columns[i] === fm.disposalDate || columns[i] === fm.date) && val !== "") {
          val = importNormalizeExcelDate(val);
        }
        obj[columns[i]] = val;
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
      ps: find([/^police\s*station$/i, /^merge\s*ps/i, /^ps$/i, /station/i, /unit/i]),
      crNo: find([/^fir\s*no$/i, /^cr\.?\s*no$/i, /crime\s*no/i, /fir\s*num/i, /^cr$/i]),
      date: find([/^fir\s*dt$/i, /fir.*date/i, /reg.*date/i, /^date$/i]),
      year: find([/^year$/i]),
      crimeHead: find([/crime\s*head/i]),
      actType: find([/act\s*type/i]),
      gravity: find([/gravity/i]),
      sections: find([/acts\s*&\s*sec/i, /section/i, /ipc|bns/i, /law/i]),
      oldReason: find([/old\s*reason/i]),
      status: find([/^reason\s*for\s*ui$/i, /^status$/i, /stage/i, /case\s*status/i]),
      disposalDate: find([/date\s*of\s*charge/i, /disposal/i]),
      remarks: find([/any\s*remarks/i, /remark/i, /note/i])
    };
  }

  function classifyStatus(statusText) {
    const s = String(statusText || "").trim().toLowerCase();
    if (!s) return "pending";
    if (/(returned\s*f[ro]{2}m\s*court|returned)/i.test(s)) {
      return "pending";
    }
    if (/(being\s*charged|being\s*referd|being\s*referred|charged|charge\s*sheet|\bcs\b|police\s*disposal|final\s*report|referred|refered|disposed|closed|convicted|acquitted|compounded|transferred|\bfr\b|\bui\s*completed\b)/i.test(s)) {
      return "disposed";
    }
    return "pending";
  }

  function applyHeaderWrapStyle(ws, colCount) {
    const headerStyle = {
      font: { bold: true, sz: 11, color: { rgb: "0F172A" } },
      fill: { fgColor: { rgb: "FCE4D6" } },
      alignment: { wrapText: true, vertical: "center", horizontal: "center" },
      border: {
        top: { style: "thin", color: { rgb: "94A3B8" } },
        bottom: { style: "thin", color: { rgb: "94A3B8" } },
        left: { style: "thin", color: { rgb: "94A3B8" } },
        right: { style: "thin", color: { rgb: "94A3B8" } }
      }
    };
    for (let c = 0; c < colCount; c++) {
      const addr = XLSX.utils.encode_cell({ r: 0, c });
      if (ws[addr]) {
        ws[addr].s = headerStyle;
      }
    }
    ws["!rows"] = [{ hpt: 52 }];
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
      let maxDataLen = 10;
      for (let i = 0; i < Math.min(exportRows.length, 300); i++) {
        const len = String(exportRows[i][col] || "").length;
        if (len > maxDataLen) maxDataLen = len;
      }
      const headerWidth = Math.min(col.length + 2, 24);
      return { wch: Math.min(Math.max(maxDataLen + 2, headerWidth, 10), 32) };
    });
    applyHeaderWrapStyle(ws, columns.length);
    XLSX.utils.book_append_sheet(wb, ws, (sheetName || "UI Cases").slice(0, 31));

    if (includeSummary && rows.length > 0) {
      const summaryData = buildSummarySheetRows(rows, fieldMap);
      const summaryWs = XLSX.utils.aoa_to_sheet(summaryData);
      summaryWs["!cols"] = [{ wch: 32 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
      XLSX.utils.book_append_sheet(wb, summaryWs, "Summary");
    }

    XLSX.writeFile(wb, fileName);
  }

  function exportMatrixToExcel({ fileName, sheetName, headers, aoaRows }) {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([headers, ...aoaRows]);
    ws["!cols"] = headers.map((h, idx) => {
      if (idx === 0) return { wch: 8 };
      if (idx === 1) return { wch: 26 };
      return { wch: Math.min(Math.max(String(h).length > 16 ? 18 : String(h).length + 3, 12), 22) };
    });
    applyHeaderWrapStyle(ws, headers.length);
    XLSX.utils.book_append_sheet(wb, ws, (sheetName || "Reason Wise PS").slice(0, 31));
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
      "S.No": "1",
      "Police Station": "Srikakulam I Town PS",
      "FIR NO": "142/2025",
      "ACTS & SEC": "U/s 303(2) BNS",
      "FIR DT": "14-04-2025",
      "Year": "2025",
      "Crime Head": "Theft",
      "Act Type": "BNS",
      "Gravity Type": "Non-Grave",
      "Old Reason for UI": "Want of clues",
      "Reason for UI": "For FSL Analysis reports",
      "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "15-01-2027",
      "Any Remarks (PR No. CC No, Refered C. No)": "FSL report awaited",
      "Merge PS Names": "Srikakulam I Town"
    };
    const ws = XLSX.utils.json_to_sheet([sampleRow], { header: STANDARD_COLUMNS });
    ws["!cols"] = STANDARD_COLUMNS.map((c) => ({ wch: Math.min(Math.max(c.length + 2, 12), 26) }));
    applyHeaderWrapStyle(ws, STANDARD_COLUMNS.length);
    XLSX.utils.book_append_sheet(wb, ws, "UI Cases");
    XLSX.writeFile(wb, "UI_Cases_Template.xlsx");
  }

  function getDemoDataset() {
    const columns = [...STANDARD_COLUMNS];
    const sampleData = [
      {
        "S.No": "1",
        "Police Station": "Srikakulam I Town PS",
        "FIR NO": "118/2025",
        "ACTS & SEC": "U/s 303(2) BNS",
        "FIR DT": "12-03-2025",
        "Year": "2025",
        "Crime Head": "Ordinary Theft",
        "Act Type": "BNS",
        "Gravity Type": "Non-Grave",
        "Old Reason for UI": "Want of clues",
        "Reason for UI": "For RFSL Analysis reports",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "20-01-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "RFSL Fingerprint report awaited",
        "Merge PS Names": "Srikakulam I Town"
      },
      {
        "S.No": "2",
        "Police Station": "Srikakulam II Town PS",
        "FIR NO": "85/2025",
        "ACTS & SEC": "U/s 118(1), 351(2) BNS",
        "FIR DT": "04-02-2025",
        "Year": "2025",
        "Crime Head": "Hurt",
        "Act Type": "BNS",
        "Gravity Type": "Non-Grave",
        "Old Reason for UI": "Wound Certificate",
        "Reason for UI": "Wound Certificate",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "10-01-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "Wound certificate pending from RIMS",
        "Merge PS Names": "Srikakulam II Town"
      },
      {
        "S.No": "3",
        "Police Station": "Tekkali PS",
        "FIR NO": "204/2025",
        "ACTS & SEC": "U/s 318(4) BNS",
        "FIR DT": "19-07-2025",
        "Year": "2025",
        "Crime Head": "Cheating",
        "Act Type": "BNS",
        "Gravity Type": "Grave",
        "Old Reason for UI": "For Arrest of Accused",
        "Reason for UI": "For Arrest of Accused",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "30-01-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "A1 absconding, special team sent",
        "Merge PS Names": "Tekkali"
      },
      {
        "S.No": "4",
        "Police Station": "Palakonda PS",
        "FIR NO": "64/2026",
        "ACTS & SEC": "U/s 281, 125(a) BNS",
        "FIR DT": "18-08-2026",
        "Year": "2026",
        "Crime Head": "Road Accident",
        "Act Type": "BNS",
        "Gravity Type": "Non-Grave",
        "Old Reason for UI": "MVI Report Pending",
        "Reason for UI": "MVI Report Pending",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "12-10-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "MVI inspection report awaited",
        "Merge PS Names": "Palakonda"
      },
      {
        "S.No": "5",
        "Police Station": "Palasa Kasibugga PS",
        "FIR NO": "91/2026",
        "ACTS & SEC": "U/s 85 BNS & 3,4 DP Act",
        "FIR DT": "22-09-2026",
        "Year": "2026",
        "Crime Head": "498A / Dowry",
        "Act Type": "BNS & SLL",
        "Gravity Type": "Non-Grave",
        "Old Reason for UI": "Some more witnesses",
        "Reason for UI": "Being Charged",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "15-12-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "CC No. 412/2026 JFCM Palasa",
        "Merge PS Names": "Kasibugga"
      },
      {
        "S.No": "6",
        "Police Station": "Amadalavalasa PS",
        "FIR NO": "153/2024",
        "ACTS & SEC": "U/s 305 BNS",
        "FIR DT": "10-11-2024",
        "Year": "2024",
        "Crime Head": "House Breaking",
        "Act Type": "BNS",
        "Gravity Type": "Grave",
        "Old Reason for UI": "Want of clues",
        "Reason for UI": "For Legal Opinion",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "18-02-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "PR No. 89/2024",
        "Merge PS Names": "Amadalavalasa"
      },
      {
        "S.No": "7",
        "Police Station": "Narasannapeta PS",
        "FIR NO": "45/2022",
        "ACTS & SEC": "U/s 420, 406 IPC",
        "FIR DT": "15-08-2022",
        "Year": "2022",
        "Crime Head": "Cheating",
        "Act Type": "IPC",
        "Gravity Type": "Grave",
        "Old Reason for UI": "Pending records from other depts.,",
        "Reason for UI": "Pending records from other depts.,",
        "Date of Charge/Police Disposal/Reason Wise(FSL,RFSL,REL, Legal Opinion, Pending documets, Other Dep)": "12-03-2026",
        "Any Remarks (PR No. CC No, Refered C. No)": "Audit statement awaited from cooperative dept",
        "Merge PS Names": "Narasannapeta"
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
    readWorkbookBuffer,
    readWorkbookFile,
    parseWorksheet,
    detectFieldMap,
    classifyStatus,
    parseFlexibleDate,
    importNormalizeExcelDate,
    normalizeToDDMMYYYY,
    toISODate,
    getAgeMonths,
    formatTimestampNow,
    exportToExcel,
    exportMatrixToExcel,
    exportToCSV,
    downloadBlankTemplate,
    getDemoDataset
  };
})();
