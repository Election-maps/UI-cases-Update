(() => {
  "use strict";

  const PORTAL_USER = "DCRBSKL";
  const PORTAL_PASS = "DCRBSKL";
  const AUTH_STORAGE_KEY = "ui_cases_portal_user";
  const ADMIN_PASSWORD = "Admin123";
  const GH_OWNER = "Election-maps";
  const GH_REPO = "UI-cases-Update";
  const GH_BRANCH = "main";
  const GH_DATA_PATH = "data/ui_cases.json";
  const GH_TOKEN_STORAGE_KEY = "ui_cases_gh_token";

  const QUICK_STATUSES = [
    "SC/PRC/CC No. Awaited",
    "Charge Sheet returned form court",
    "For Arrest of Accused",
    "Being Charged",
    "Being Referd",
    "Want of clues",
    "Wound Certificate",
    "PM Certificate",
    "For Legal Opinion",
    "MVI Report Pending",
    "Revenue records awaited",
    "Pending records from other depts.,",
    "Some more witnesses",
    "For FSL Analysis reports",
    "For RFSL Analysis reports",
    "For REL Analysis reports",
    "Court Orders Pending",
    "For Suspect Verification",
    "Court Stay Order"
  ];

  const state = {
    fileName: "",
    sheetName: "",
    columns: [],
    hiddenColumns: new Set(),
    rows: [],
    fieldMap: {},
    filters: {
      search: "",
      ps: "",
      year: "",
      crimeHead: "",
      status: "",
      age: "",
      modifiedOnly: false,
      kpiMode: "all"
    },
    sort: { column: "", dir: null },
    page: 1,
    pageSize: 50,
    undoStack: [],
    activeDrawerRowId: null,
    isCreatingNew: false,
    adminUnlocked: false,
    activeView: "dashboard",
    publishedAt: "",
    pendingRemoteUpdate: null,
    pendingUnlockCallback: null,
    pendingWorkbook: null,
    pendingFileName: ""
  };

  // DOM Elements
  const el = {
    loginScreen: document.getElementById("loginScreen"),
    loginForm: document.getElementById("loginForm"),
    loginUserInput: document.getElementById("loginUserInput"),
    loginPassInput: document.getElementById("loginPassInput"),
    loginErrorMsg: document.getElementById("loginErrorMsg"),
    appShell: document.getElementById("appShell"),
    btnLogout: document.getElementById("btnLogout"),
    datasetMeta: document.getElementById("datasetMeta"),
    excelFileInput: document.getElementById("excelFileInput"),
    btnImportExcel: document.getElementById("btnImportExcel"),
    btnPublishList: document.getElementById("btnPublishList"),
    btnExportExcel: document.getElementById("btnExportExcel"),
    btnSummaryModal: document.getElementById("btnSummaryModal"),
    syncBanner: document.getElementById("syncBanner"),
    btnApplySyncUpdate: document.getElementById("btnApplySyncUpdate"),
    btnThemeToggle: document.getElementById("btnThemeToggle"),
    themeIconSun: document.getElementById("themeIconSun"),
    themeIconMoon: document.getElementById("themeIconMoon"),
    emptyState: document.getElementById("emptyState"),
    dropzone: document.getElementById("dropzone"),
    btnEmptyImport: document.getElementById("btnEmptyImport"),
    btnLoadDemo: document.getElementById("btnLoadDemo"),
    btnDownloadTemplate: document.getElementById("btnDownloadTemplate"),
    workspace: document.getElementById("workspace"),
    tabCasesCount: document.getElementById("tabCasesCount"),
    dashboardSection: document.getElementById("dashboardSection"),
    dashboardPanels: document.getElementById("dashboardPanels"),
    casesSection: document.getElementById("casesSection"),
    casesSectionSub: document.getElementById("casesSectionSub"),
    reasonPsSection: document.getElementById("reasonPsSection"),
    reasonPsSub: document.getElementById("reasonPsSub"),
    reasonPsScope: document.getElementById("reasonPsScope"),
    reasonPsHideZero: document.getElementById("reasonPsHideZero"),
    btnExportReasonPs: document.getElementById("btnExportReasonPs"),
    reasonPsHead: document.getElementById("reasonPsHead"),
    reasonPsBody: document.getElementById("reasonPsBody"),
    kpiTotal: document.getElementById("kpiTotal"),
    kpiPending: document.getElementById("kpiPending"),
    kpiDisposed: document.getElementById("kpiDisposed"),
    kpiOverdue: document.getElementById("kpiOverdue"),
    kpiModified: document.getElementById("kpiModified"),
    kpiFilteredNote: document.getElementById("kpiFilteredNote"),
    searchInput: document.getElementById("searchInput"),
    filterPS: document.getElementById("filterPS"),
    filterYear: document.getElementById("filterYear"),
    filterCrimeHead: document.getElementById("filterCrimeHead"),
    filterStatus: document.getElementById("filterStatus"),
    filterAge: document.getElementById("filterAge"),
    filterModifiedOnly: document.getElementById("filterModifiedOnly"),
    btnResetFilters: document.getElementById("btnResetFilters"),
    btnAddCase: document.getElementById("btnAddCase"),
    btnAddColumn: document.getElementById("btnAddColumn"),
    btnManageColumns: document.getElementById("btnManageColumns"),
    visibleColCount: document.getElementById("visibleColCount"),
    btnUndo: document.getElementById("btnUndo"),
    tableHead: document.getElementById("tableHead"),
    tableBody: document.getElementById("tableBody"),
    paginationInfo: document.getElementById("paginationInfo"),
    pageSizeSelect: document.getElementById("pageSizeSelect"),
    btnPrevPage: document.getElementById("btnPrevPage"),
    btnNextPage: document.getElementById("btnNextPage"),
    pageLabel: document.getElementById("pageLabel"),
    // Drawer
    drawerBackdrop: document.getElementById("drawerBackdrop"),
    drawerTitle: document.getElementById("drawerTitle"),
    drawerSubtitle: document.getElementById("drawerSubtitle"),
    btnDrawerPrev: document.getElementById("btnDrawerPrev"),
    btnDrawerNext: document.getElementById("btnDrawerNext"),
    btnCloseDrawer: document.getElementById("btnCloseDrawer"),
    drawerForm: document.getElementById("drawerForm"),
    btnDrawerRevert: document.getElementById("btnDrawerRevert"),
    btnDrawerCancel: document.getElementById("btnDrawerCancel"),
    btnDrawerSave: document.getElementById("btnDrawerSave"),
    btnDrawerSaveNext: document.getElementById("btnDrawerSaveNext"),
    // Import Modal
    importModalBackdrop: document.getElementById("importModalBackdrop"),
    btnCloseImportModal: document.getElementById("btnCloseImportModal"),
    importFileName: document.getElementById("importFileName"),
    importSheetSelect: document.getElementById("importSheetSelect"),
    importModeSelect: document.getElementById("importModeSelect"),
    importPreviewMeta: document.getElementById("importPreviewMeta"),
    importPreviewTable: document.getElementById("importPreviewTable"),
    btnCancelImport: document.getElementById("btnCancelImport"),
    btnConfirmImport: document.getElementById("btnConfirmImport"),
    // Summary Modal
    summaryModalBackdrop: document.getElementById("summaryModalBackdrop"),
    btnCloseSummaryModal: document.getElementById("btnCloseSummaryModal"),
    summaryModalBody: document.getElementById("summaryModalBody"),
    btnCloseSummaryBtn: document.getElementById("btnCloseSummaryBtn"),
    btnExportSummaryExcel: document.getElementById("btnExportSummaryExcel"),
    // Utility Modal
    utilityModalBackdrop: document.getElementById("utilityModalBackdrop"),
    utilityModalTitle: document.getElementById("utilityModalTitle"),
    utilityModalBody: document.getElementById("utilityModalBody"),
    utilityModalFooter: document.getElementById("utilityModalFooter"),
    btnCloseUtilityModal: document.getElementById("btnCloseUtilityModal"),
    publishModalBackdrop: document.getElementById("publishModalBackdrop"),
    publishForm: document.getElementById("publishForm"),
    publishSummaryText: document.getElementById("publishSummaryText"),
    githubTokenInput: document.getElementById("githubTokenInput"),
    rememberTokenCb: document.getElementById("rememberTokenCb"),
    publishErrorMsg: document.getElementById("publishErrorMsg"),
    btnClosePublishModal: document.getElementById("btnClosePublishModal"),
    btnCancelPublish: document.getElementById("btnCancelPublish"),
    btnConfirmPublish: document.getElementById("btnConfirmPublish"),
    btnDownloadPublishedJson: document.getElementById("btnDownloadPublishedJson"),
    passwordModalBackdrop: document.getElementById("passwordModalBackdrop"),
    passwordModalForm: document.getElementById("passwordModalForm"),
    adminPasswordInput: document.getElementById("adminPasswordInput"),
    passwordErrorMsg: document.getElementById("passwordErrorMsg"),
    btnClosePasswordModal: document.getElementById("btnClosePasswordModal"),
    btnCancelPassword: document.getElementById("btnCancelPassword"),
    toastContainer: document.getElementById("toastContainer")
  };

  function uid() {
    return "r_" + Math.random().toString(36).slice(2, 10) + "_" + Date.now().toString(36);
  }

  function showToast(msg, type = "info") {
    const t = document.createElement("div");
    t.className = `toast ${type === "success" ? "toast-success" : type === "error" ? "toast-error" : ""}`;
    t.textContent = msg;
    el.toastContainer.appendChild(t);
    setTimeout(() => t.remove(), 3400);
  }

  function initTheme() {
    const saved = localStorage.getItem("ui_cases_theme") || "light";
    applyTheme(saved);
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    localStorage.setItem("ui_cases_theme", theme);
    if (theme === "dark") {
      el.themeIconSun.classList.remove("hidden");
      el.themeIconMoon.classList.add("hidden");
    } else {
      el.themeIconSun.classList.add("hidden");
      el.themeIconMoon.classList.remove("hidden");
    }
  }

  function pushUndo() {
    const snapshot = {
      columns: [...state.columns],
      hiddenColumns: [...state.hiddenColumns],
      rows: state.rows.map((r) => ({
        id: r.id,
        data: { ...r.data },
        original: { ...r.original },
        modified: r.modified,
        modifiedFields: [...r.modifiedFields]
      }))
    };
    state.undoStack.push(snapshot);
    if (state.undoStack.length > 20) state.undoStack.shift();
    el.btnUndo.disabled = state.undoStack.length === 0;
  }

  function undoLastAction() {
    if (state.undoStack.length === 0) return;
    const prev = state.undoStack.pop();
    state.columns = prev.columns;
    state.hiddenColumns = new Set(prev.hiddenColumns);
    state.rows = prev.rows;
    state.fieldMap = ExcelEngine.detectFieldMap(state.columns);
    el.btnUndo.disabled = state.undoStack.length === 0;
    persistAndRender("Undid last change");
  }

  let saveTimer = null;
  function scheduleSave() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {
      const payload = {
        fileName: state.fileName,
        sheetName: state.sheetName,
        columns: state.columns,
        hiddenColumns: [...state.hiddenColumns],
        rows: state.rows,
        publishedAt: state.publishedAt || ""
      };
      await CasesDB.save(payload);
    }, 180);
  }

  function persistAndRender(toastMsg) {
    scheduleSave();
    renderAll();
    if (toastMsg) showToast(toastMsg, "success");
  }

  function loadDataset({ fileName, sheetName, columns, rows, mode = "replace", publishedAt = "" }) {
    pushUndo();

    const finalCols = [...columns];

    if (mode === "replace" || state.rows.length === 0) {
      state.fileName = fileName;
      state.sheetName = sheetName;
      state.columns = finalCols;
      state.hiddenColumns = new Set();
      state.publishedAt = publishedAt;
      state.rows = rows.map((raw) => {
        const data = {};
        for (const c of finalCols) data[c] = raw[c] ?? "";
        return {
          id: uid(),
          data,
          original: { ...data },
          modified: false,
          modifiedFields: []
        };
      });
      resetFiltersState();
    } else if (mode === "append") {
      for (const c of finalCols) {
        if (!state.columns.includes(c)) state.columns.push(c);
      }
      for (const raw of rows) {
        const data = {};
        for (const c of state.columns) data[c] = raw[c] ?? "";
        state.rows.push({
          id: uid(),
          data,
          original: { ...data },
          modified: false,
          modifiedFields: []
        });
      }
    } else if (mode === "merge") {
      for (const c of finalCols) {
        if (!state.columns.includes(c)) state.columns.push(c);
      }
      const fm = ExcelEngine.detectFieldMap(state.columns);
      const makeKey = (obj) => {
        const cr = fm.crNo ? String(obj[fm.crNo] || "").trim().toLowerCase() : "";
        const ps = fm.ps ? String(obj[fm.ps] || "").trim().toLowerCase() : "";
        return cr ? `${ps}::${cr}` : "";
      };
      const indexByKey = new Map();
      state.rows.forEach((r) => {
        const k = makeKey(r.data);
        if (k) indexByKey.set(k, r);
      });

      let updatedCount = 0;
      let addedCount = 0;
      for (const raw of rows) {
        const k = makeKey(raw);
        const existing = k ? indexByKey.get(k) : null;
        if (existing) {
          for (const c of finalCols) {
            const incoming = raw[c] ?? "";
            if (incoming !== "" && incoming !== existing.data[c]) {
              existing.data[c] = incoming;
              if (!existing.modifiedFields.includes(c)) existing.modifiedFields.push(c);
              existing.modified = true;
            }
          }
          updatedCount++;
        } else {
          const data = {};
          for (const c of state.columns) data[c] = raw[c] ?? "";
          state.rows.push({
            id: uid(),
            data,
            original: { ...data },
            modified: true,
            modifiedFields: [...finalCols]
          });
          addedCount++;
        }
      }
      showToast(`Smart Merge: ${updatedCount} updated, ${addedCount} added`, "success");
    }

    state.fieldMap = ExcelEngine.detectFieldMap(state.columns);
    state.page = 1;
    scheduleSave();
    renderAll();
  }

  function isBefore2023(row) {
    const fm = state.fieldMap;
    const d = row.data;
    if (fm.year && d[fm.year]) {
      const yr = parseInt(String(d[fm.year]).trim(), 10);
      if (!isNaN(yr) && yr > 1900) return yr < 2023;
    }
    if (fm.date && d[fm.date]) {
      const dt = ExcelEngine.parseFlexibleDate(d[fm.date]);
      if (dt) return dt.getFullYear() < 2023;
    }
    return false;
  }

  function isProtectedColumn(colName) {
    const idx = state.columns.indexOf(colName);
    const oldIdx = state.columns.findIndex((c) => /^\s*old\s*reason/i.test(c));
    if (oldIdx !== -1 && idx !== -1) {
      return idx <= oldIdx;
    }
    return /^(s\.?no|sl\.?no|police\s*station|fir\s*no|cr\.?\s*no|acts|fir\s*dt|year|crime\s*head|act\s*type|gravity\s*type|old\s*reason)/i.test(colName);
  }

  function updateLockUI() {
    // Lock state is enforced automatically on protected columns and Excel import
  }

  function requireAdminUnlock(onSuccess) {
    if (state.adminUnlocked) {
      onSuccess();
      return;
    }
    state.pendingUnlockCallback = onSuccess;
    el.adminPasswordInput.value = "";
    el.passwordErrorMsg.classList.add("hidden");
    el.passwordModalBackdrop.classList.remove("hidden");
    setTimeout(() => el.adminPasswordInput.focus(), 40);
  }

  function closePasswordModal() {
    el.passwordModalBackdrop.classList.add("hidden");
    el.adminPasswordInput.value = "";
    el.passwordErrorMsg.classList.add("hidden");
    state.pendingUnlockCallback = null;
  }

  function resetFiltersState() {
    state.filters = {
      search: "",
      ps: "",
      year: "",
      crimeHead: "",
      status: "",
      age: "",
      modifiedOnly: false,
      kpiMode: "all"
    };
    state.sort = { column: "", dir: null };
    el.searchInput.value = "";
    el.filterPS.value = "";
    el.filterYear.value = "";
    el.filterCrimeHead.value = "";
    el.filterStatus.value = "";
    el.filterAge.value = "";
    el.filterModifiedOnly.checked = false;
  }

  function getFilteredRows() {
    const fm = state.fieldMap;
    const q = state.filters.search.trim().toLowerCase();

    let result = state.rows.filter((row) => {
      const d = row.data;

      if (state.filters.modifiedOnly && !row.modified) return false;
      if (state.filters.kpiMode === "modified" && !row.modified) return false;

      if (state.filters.kpiMode === "pending") {
        const st = fm.status ? d[fm.status] : "";
        if (ExcelEngine.classifyStatus(st) === "disposed") return false;
      } else if (state.filters.kpiMode === "disposed") {
        const st = fm.status ? d[fm.status] : "";
        if (ExcelEngine.classifyStatus(st) !== "disposed") return false;
      } else if (state.filters.kpiMode === "overdue") {
        const st = fm.status ? d[fm.status] : "";
        if (ExcelEngine.classifyStatus(st) === "disposed") return false;
        if (!isBefore2023(row)) return false;
      } else if (state.filters.kpiMode === "actual_ui") {
        const st = fm.status ? String(d[fm.status] || "").trim().toLowerCase() : "";
        if (st === "sc/prc/cc no. awaited") return false;
      }

      if (state.filters.ps && fm.ps && d[fm.ps] !== state.filters.ps) return false;
      if (state.filters.year && fm.year && d[fm.year] !== state.filters.year) return false;
      if (state.filters.crimeHead && fm.crimeHead && d[fm.crimeHead] !== state.filters.crimeHead) return false;
      if (state.filters.status && fm.status && d[fm.status] !== state.filters.status) return false;

      if (state.filters.age && fm.date) {
        const m = ExcelEngine.getAgeMonths(d[fm.date]);
        if (m === null) return false;
        if (state.filters.age === "0-3m" && m > 3) return false;
        if (state.filters.age === "3-6m" && (m <= 3 || m > 6)) return false;
        if (state.filters.age === "6-12m" && (m <= 6 || m > 12)) return false;
        if (state.filters.age === "12m+" && m <= 12) return false;
      }

      if (q) {
        let matched = false;
        for (const col of state.columns) {
          if (String(d[col] || "").toLowerCase().includes(q)) {
            matched = true;
            break;
          }
        }
        if (!matched) return false;
      }

      return true;
    });

    if (state.sort.column && state.sort.dir) {
      const col = state.sort.column;
      const mult = state.sort.dir === "asc" ? 1 : -1;
      result = [...result].sort((a, b) => {
        const va = String(a.data[col] ?? "").trim();
        const vb = String(b.data[col] ?? "").trim();
        if (va === vb) return 0;
        if (!va) return 1;
        if (!vb) return -1;
        const na = Number(va);
        const nb = Number(vb);
        if (!isNaN(na) && !isNaN(nb)) return (na - nb) * mult;
        return va.localeCompare(vb, undefined, { numeric: true, sensitivity: "base" }) * mult;
      });
    }

    return result;
  }

  function renderAll() {
    const hasData = state.columns.length > 0;
    el.emptyState.classList.toggle("hidden", hasData);
    el.workspace.classList.toggle("hidden", !hasData);
    el.btnExportExcel.disabled = !hasData;
    el.btnPublishList.disabled = !hasData;
    el.btnSummaryModal.disabled = !hasData;

    if (!hasData) {
      el.datasetMeta.textContent = "No Excel file loaded — import an .xlsx/.csv file or load a template";
      return;
    }

    const modifiedTotal = state.rows.filter((r) => r.modified).length;
    el.datasetMeta.textContent = `${state.fileName} (${state.sheetName}) • ${state.rows.length} cases • ${modifiedTotal} updated`;

    populateFilterDropdowns();
    updateLockUI();
    const filtered = getFilteredRows();
    updateKPIs(filtered.length);
    renderDashboardPanels();
    renderReasonPsMatrix();
    applyViewVisibility();
    el.tabCasesCount.textContent = filtered.length;
    el.casesSectionSub.textContent = filtered.length === state.rows.length
      ? `${state.rows.length} total UI cases`
      : `Filtered: ${filtered.length} of ${state.rows.length} cases`;
    renderTable(filtered);
  }

  function applyViewVisibility() {
    const view = state.activeView;
    el.dashboardSection.classList.toggle("hidden", view !== "dashboard");
    el.casesSection.classList.toggle("hidden", view !== "cases");
    el.reasonPsSection.classList.toggle("hidden", view !== "reason-ps");
    document.querySelectorAll(".view-tab").forEach((btn) => {
      const active = btn.getAttribute("data-view") === view;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", active ? "true" : "false");
    });
  }

  function setActiveView(view) {
    state.activeView = view;
    applyViewVisibility();
    if (view === "dashboard") renderDashboardPanels();
    if (view === "reason-ps") renderReasonPsMatrix();
  }

  function buildReasonPsMatrixData() {
    const fm = state.fieldMap;
    const scope = el.reasonPsScope ? el.reasonPsScope.value : "pending";
    const hideZero = el.reasonPsHideZero ? el.reasonPsHideZero.checked : false;

    const pendingRows = state.rows.filter((r) => {
      if (scope === "before2023" && !isBefore2023(r)) return false;
      return true;
    });

    // Include all 19 Reason for UI options plus any extra reason values present in the sheet
    const pendingReasonList = [...QUICK_STATUSES];
    const extraReasons = new Set();
    let hasBlank = false;
    for (const r of pendingRows) {
      const val = fm.status ? String(r.data[fm.status] || "").trim() : "";
      if (!val) {
        hasBlank = true;
      } else if (!pendingReasonList.includes(val)) {
        extraReasons.add(val);
      }
    }
    let reasonCols = [...pendingReasonList, ...extraReasons];
    if (hasBlank) reasonCols.push("(Blank)");

    const psMap = new Map();
    for (const r of pendingRows) {
      const ps = (fm.ps && String(r.data[fm.ps] || "").trim()) || "(Unspecified)";
      const reason = (fm.status && String(r.data[fm.status] || "").trim()) || "(Blank)";
      if (!psMap.has(ps)) psMap.set(ps, new Map());
      const m = psMap.get(ps);
      m.set(reason, (m.get(reason) || 0) + 1);
    }

    // Also include Police Stations with 0 pending (from full dataset) if scope is "pending"
    if (fm.ps && scope === "pending") {
      for (const r of state.rows) {
        const ps = String(r.data[fm.ps] || "").trim();
        if (ps && !psMap.has(ps)) psMap.set(ps, new Map());
      }
    }

    const colTotals = new Map();
    for (const rc of reasonCols) colTotals.set(rc, 0);
    for (const m of psMap.values()) {
      for (const [rc, cnt] of m.entries()) {
        colTotals.set(rc, (colTotals.get(rc) || 0) + cnt);
      }
    }

    if (hideZero) {
      reasonCols = reasonCols.filter((rc) => (colTotals.get(rc) || 0) > 0);
    }

    const psEntries = [...psMap.entries()].sort((a, b) => {
      const totA = [...a[1].values()].reduce((s, v) => s + v, 0);
      const totB = [...b[1].values()].reduce((s, v) => s + v, 0);
      if (totB !== totA) return totB - totA;
      return a[0].localeCompare(b[0]);
    });

    return { pendingRows, reasonCols, psEntries, colTotals, scope };
  }

  function renderReasonPsMatrix() {
    if (!el.reasonPsHead || !el.reasonPsBody || state.rows.length === 0) return;
    const { pendingRows, reasonCols, psEntries, colTotals, scope } = buildReasonPsMatrixData();

    el.reasonPsSub.textContent = `${pendingRows.length} ${scope === "before2023" ? "Before 2023 " : ""}pending cases across ${psEntries.length} Police Stations — click any count to view cases`;

    el.reasonPsHead.innerHTML = "";
    const htr = document.createElement("tr");

    const thSno = document.createElement("th");
    thSno.textContent = "S.No";
    thSno.style.minWidth = "54px";
    htr.appendChild(thSno);

    const thPs = document.createElement("th");
    thPs.className = "col-ps-sticky";
    thPs.textContent = "Police Station";
    htr.appendChild(thPs);

    for (const rc of reasonCols) {
      const th = document.createElement("th");
      const inner = document.createElement("div");
      inner.className = "th-inner";
      inner.style.maxWidth = "135px";
      inner.textContent = rc;
      th.appendChild(inner);
      htr.appendChild(th);
    }

    const thTot = document.createElement("th");
    thTot.className = "col-total-sticky";
    thTot.textContent = "Total Pending";
    htr.appendChild(thTot);
    el.reasonPsHead.appendChild(htr);

    el.reasonPsBody.innerHTML = "";
    if (psEntries.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = reasonCols.length + 3;
      td.style.padding = "28px";
      td.style.color = "var(--text-muted)";
      td.textContent = "No pending UI cases found for this scope.";
      tr.appendChild(td);
      el.reasonPsBody.appendChild(tr);
      return;
    }

    const frag = document.createDocumentFragment();
    let grandTotal = 0;

    psEntries.forEach(([ps, m], idx) => {
      const tr = document.createElement("tr");
      const tdSno = document.createElement("td");
      tdSno.textContent = String(idx + 1);
      tr.appendChild(tdSno);

      const tdPs = document.createElement("td");
      tdPs.className = "col-ps-sticky matrix-ps-link";
      tdPs.textContent = ps;
      tdPs.title = "Click to view all pending cases for this Police Station";
      tdPs.addEventListener("click", () => {
        resetFiltersState();
        if (ps !== "(Unspecified)") {
          state.filters.ps = ps;
          el.filterPS.value = ps;
        }
        state.filters.kpiMode = scope === "before2023" ? "overdue" : "all";
        state.page = 1;
        state.activeView = "cases";
        renderAll();
      });
      tr.appendChild(tdPs);

      let rowTotal = 0;
      for (const rc of reasonCols) {
        const cnt = m.get(rc) || 0;
        rowTotal += cnt;
        const td = document.createElement("td");
        if (cnt > 0) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "matrix-count-btn";
          btn.textContent = String(cnt);
          btn.title = `${ps} — ${rc}: ${cnt} case(s)`;
          btn.addEventListener("click", () => {
            resetFiltersState();
            if (ps !== "(Unspecified)") {
              state.filters.ps = ps;
              el.filterPS.value = ps;
            }
            if (rc !== "(Blank)") {
              state.filters.status = rc;
              el.filterStatus.value = rc;
            }
            if (scope === "before2023") {
              state.filters.kpiMode = "overdue";
            }
            state.page = 1;
            state.activeView = "cases";
            renderAll();
          });
          td.appendChild(btn);
        } else {
          const span = document.createElement("span");
          span.className = "matrix-zero";
          span.textContent = "0";
          td.appendChild(span);
        }
        tr.appendChild(td);
      }

      grandTotal += rowTotal;
      const tdTot = document.createElement("td");
      tdTot.className = "col-total-sticky";
      tdTot.textContent = String(rowTotal);
      tr.appendChild(tdTot);
      frag.appendChild(tr);
    });

    // Grand Total row
    const totTr = document.createElement("tr");
    totTr.className = "matrix-total-row";
    const tSno = document.createElement("td");
    tSno.textContent = "";
    const tPs = document.createElement("td");
    tPs.className = "col-ps-sticky";
    tPs.textContent = "Grand Total";
    totTr.append(tSno, tPs);

    for (const rc of reasonCols) {
      const td = document.createElement("td");
      td.textContent = String(colTotals.get(rc) || 0);
      totTr.appendChild(td);
    }
    const tGrand = document.createElement("td");
    tGrand.className = "col-total-sticky";
    tGrand.textContent = String(grandTotal);
    totTr.appendChild(tGrand);
    frag.appendChild(totTr);

    el.reasonPsBody.appendChild(frag);
  }

  function exportReasonPsMatrix() {
    if (state.rows.length === 0) return;
    const { reasonCols, psEntries, colTotals, scope } = buildReasonPsMatrixData();
    const headers = ["S.No", "Police Station", ...reasonCols, "Total Pending"];
    const aoaRows = [];
    let grandTotal = 0;

    psEntries.forEach(([ps, m], idx) => {
      let rowTot = 0;
      const counts = reasonCols.map((rc) => {
        const c = m.get(rc) || 0;
        rowTot += c;
        return c;
      });
      grandTotal += rowTot;
      aoaRows.push([idx + 1, ps, ...counts, rowTot]);
    });

    aoaRows.push(["", "Grand Total", ...reasonCols.map((rc) => colTotals.get(rc) || 0), grandTotal]);

    const dateTag = new Date().toISOString().slice(0, 10);
    const prefix = scope === "before2023" ? "Reason_Wise_Before2023_PS" : "Reason_Wise_Pending_PS";
    ExcelEngine.exportMatrixToExcel({
      fileName: `${prefix}_${dateTag}.xlsx`,
      sheetName: "Reason Wise PS",
      headers,
      aoaRows
    });
    showToast("Exported Reason-wise Pending (PS-wise) report", "success");
  }

  function renderDashboardPanels() {
    if (!el.dashboardPanels || state.rows.length === 0) return;
    const fm = state.fieldMap;
    const expanded = state.activeView === "dashboard";
    el.dashboardPanels.innerHTML = "";

    // 1. Police Station-wise Summary Table
    const psCard = document.createElement("div");
    psCard.className = "dash-card";
    const psHeader = document.createElement("div");
    psHeader.className = "dash-card-header";
    const psTitle = document.createElement("h3");
    psTitle.textContent = "Police Station-wise Summary";
    const psHint = document.createElement("span");
    psHint.textContent = "Click row to filter";
    psHeader.append(psTitle, psHint);

    const psBody = document.createElement("div");
    psBody.className = expanded ? "dash-card-body is-expanded" : "dash-card-body";
    if (fm.ps) {
      const psMap = new Map();
      let totAll = 0;
      let totAwaited = 0;
      let totActual = 0;
      let totBefore2023 = 0;

      for (const r of state.rows) {
        const ps = r.data[fm.ps] || "(Unspecified)";
        if (!psMap.has(ps)) psMap.set(ps, { total: 0, awaited: 0, actual: 0, before2023: 0 });
        const st = psMap.get(ps);
        st.total++;
        totAll++;
        const reasonVal = fm.status ? String(r.data[fm.status] || "").trim() : "";
        if (reasonVal.toLowerCase() === "sc/prc/cc no. awaited") {
          st.awaited++;
          totAwaited++;
        } else {
          st.actual++;
          totActual++;
        }
        const kind = ExcelEngine.classifyStatus(reasonVal);
        if (kind !== "disposed" && isBefore2023(r)) {
          st.before2023++;
          totBefore2023++;
        }
      }

      const tbl = document.createElement("table");
      tbl.className = "dash-table";
      tbl.innerHTML = `<thead><tr><th>Police Station</th><th class="num">Total UI Cases</th><th class="num">SC/PRC/CC No. Awaited</th><th class="num">Actual UI Cases</th><th class="num">Before 2023</th></tr></thead>`;
      const tbody = document.createElement("tbody");
      for (const [ps, st] of [...psMap.entries()].sort((a, b) => b[1].total - a[1].total)) {
        const tr = document.createElement("tr");
        const tdName = document.createElement("td");
        tdName.textContent = ps;
        tdName.title = "Click to view all UI cases for this PS";
        tdName.addEventListener("click", () => {
          if (ps === "(Unspecified)") return;
          resetFiltersState();
          state.filters.ps = ps;
          el.filterPS.value = ps;
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        });

        const tdTot = document.createElement("td");
        tdTot.className = "num";
        tdTot.textContent = st.total;
        tdTot.addEventListener("click", () => tdName.click());

        const tdAwait = document.createElement("td");
        tdAwait.className = "num";
        tdAwait.textContent = st.awaited;
        tdAwait.title = "Click to view SC/PRC/CC No. Awaited cases for this PS";
        tdAwait.addEventListener("click", () => {
          if (ps === "(Unspecified)") return;
          resetFiltersState();
          state.filters.ps = ps;
          el.filterPS.value = ps;
          state.filters.status = "SC/PRC/CC No. Awaited";
          el.filterStatus.value = "SC/PRC/CC No. Awaited";
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        });

        const tdActual = document.createElement("td");
        tdActual.className = "num";
        tdActual.style.fontWeight = "700";
        tdActual.textContent = st.actual;
        tdActual.title = "Click to view Actual UI Cases (excluding SC/PRC/CC No. Awaited)";
        tdActual.addEventListener("click", () => {
          if (ps === "(Unspecified)") return;
          resetFiltersState();
          state.filters.ps = ps;
          el.filterPS.value = ps;
          state.filters.kpiMode = "actual_ui";
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        });

        const tdOld = document.createElement("td");
        tdOld.className = "num";
        tdOld.textContent = st.before2023;
        tdOld.addEventListener("click", () => {
          if (ps === "(Unspecified)") return;
          resetFiltersState();
          state.filters.ps = ps;
          el.filterPS.value = ps;
          state.filters.kpiMode = "overdue";
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        });

        tr.append(tdName, tdTot, tdAwait, tdActual, tdOld);
        tbody.appendChild(tr);
      }

      const totTr = document.createElement("tr");
      totTr.className = "dash-total-row";
      totTr.innerHTML = `<td>Grand Total</td><td class="num">${totAll}</td><td class="num">${totAwaited}</td><td class="num">${totActual}</td><td class="num">${totBefore2023}</td>`;
      tbody.appendChild(totTr);

      tbl.appendChild(tbody);
      psBody.appendChild(tbl);
    } else {
      psBody.innerHTML = '<div style="padding:14px;color:var(--text-muted)">No Police Station column detected</div>';
    }
    psCard.append(psHeader, psBody);
    el.dashboardPanels.appendChild(psCard);

    // Helper for Bar Cards
    const buildBarCard = (title, colName, onClickVal, colorByStatus = false) => {
      const card = document.createElement("div");
      card.className = "dash-card";
      const hdr = document.createElement("div");
      hdr.className = "dash-card-header";
      const h3 = document.createElement("h3");
      h3.textContent = title;
      const hint = document.createElement("span");
      hint.textContent = "Click to filter";
      hdr.append(h3, hint);

      const body = document.createElement("div");
      body.className = expanded ? "dash-card-body is-expanded" : "dash-card-body";
      if (!colName) {
        body.innerHTML = '<div style="padding:14px;color:var(--text-muted)">Column not present</div>';
      } else {
        const counts = new Map();
        for (const r of state.rows) {
          const v = r.data[colName] || "(Blank)";
          counts.set(v, (counts.get(v) || 0) + 1);
        }
        const list = document.createElement("div");
        list.className = "dash-bar-list";
        const total = Math.max(1, state.rows.length);
        for (const [val, cnt] of [...counts.entries()].sort((a, b) => b[1] - a[1])) {
          const item = document.createElement("div");
          item.className = "dash-bar-item";
          const top = document.createElement("div");
          top.className = "dash-bar-top";
          const lbl = document.createElement("span");
          lbl.textContent = val;
          const num = document.createElement("span");
          num.textContent = `${cnt} (${Math.round((cnt / total) * 100)}%)`;
          top.append(lbl, num);

          const track = document.createElement("div");
          track.className = "dash-bar-track";
          const fill = document.createElement("div");
          fill.className = "dash-bar-fill";
          if (colorByStatus) {
            const k = ExcelEngine.classifyStatus(val);
            if (k === "disposed") fill.classList.add("is-disposed");
            else if (k === "pending") fill.classList.add("is-pending");
          }
          fill.style.width = `${Math.max(4, Math.round((cnt / total) * 100))}%`;
          track.appendChild(fill);
          item.append(top, track);
          if (val !== "(Blank)") {
            item.addEventListener("click", () => onClickVal(val));
          }
          list.appendChild(item);
        }
        body.appendChild(list);
      }
      card.append(hdr, body);
      return card;
    };

    // 2. Reason for UI Breakdown
    el.dashboardPanels.appendChild(
      buildBarCard("Reason for UI Breakdown", fm.status, (val) => {
        state.filters.status = val;
        el.filterStatus.value = val;
        state.page = 1;
        if (state.activeView === "dashboard") state.activeView = "cases";
        renderAll();
      }, true)
    );

    // 3 & 4. Year & Crime Head panels in expanded Dashboard view
    if (expanded) {
      el.dashboardPanels.appendChild(
        buildBarCard("Year-wise UI Cases", fm.year, (val) => {
          state.filters.year = val;
          el.filterYear.value = val;
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        })
      );
      el.dashboardPanels.appendChild(
        buildBarCard("Crime Head Breakdown", fm.crimeHead, (val) => {
          state.filters.crimeHead = val;
          el.filterCrimeHead.value = val;
          state.page = 1;
          state.activeView = "cases";
          renderAll();
        })
      );
    }
  }

  function populateFilterDropdowns() {
    const fm = state.fieldMap;

    const fillSelect = (selectEl, colName, defaultLabel, currentVal) => {
      selectEl.innerHTML = "";
      const defOpt = document.createElement("option");
      defOpt.value = "";
      defOpt.textContent = defaultLabel;
      selectEl.appendChild(defOpt);

      if (!colName) {
        selectEl.disabled = true;
        return;
      }
      selectEl.disabled = false;
      const values = [...new Set(state.rows.map((r) => r.data[colName]).filter((v) => v && v.trim() !== ""))]
        .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      for (const v of values) {
        const opt = document.createElement("option");
        opt.value = v;
        opt.textContent = v;
        selectEl.appendChild(opt);
      }
      selectEl.value = values.includes(currentVal) ? currentVal : "";
    };

    fillSelect(el.filterPS, fm.ps, "All Police Stations", state.filters.ps);
    fillSelect(el.filterYear, fm.year, "All Years", state.filters.year);
    fillSelect(el.filterCrimeHead, fm.crimeHead, "All Crime Heads", state.filters.crimeHead);
    fillSelect(el.filterStatus, fm.status, "All Reasons for UI", state.filters.status);
    el.filterAge.disabled = !fm.date;
  }

  function updateKPIs(filteredCount) {
    const fm = state.fieldMap;
    let pending = 0;
    let disposed = 0;
    let overdue = 0;
    let modified = 0;

    for (const r of state.rows) {
      if (r.modified) modified++;
      const st = fm.status ? r.data[fm.status] : "";
      const kind = ExcelEngine.classifyStatus(st);
      if (kind === "disposed") {
        disposed++;
      } else {
        pending++;
        if (isBefore2023(r)) overdue++;
      }
    }

    el.kpiTotal.textContent = state.rows.length;
    el.kpiPending.textContent = pending;
    el.kpiDisposed.textContent = disposed;
    el.kpiOverdue.textContent = overdue;
    el.kpiModified.textContent = modified;
    el.kpiFilteredNote.textContent = filteredCount === state.rows.length
      ? "All loaded rows"
      : `${filteredCount} matching filters`;
  }

  function getVisibleColumns() {
    return state.columns.filter((c) => !state.hiddenColumns.has(c));
  }

  function getReasonDropdownOptions(currentVal = "") {
    const list = [...QUICK_STATUSES];
    const cur = String(currentVal || "").trim();
    if (cur && !list.includes(cur)) {
      list.unshift(cur);
    }
    return list;
  }

  function renderTable(filtered) {
    const visibleCols = getVisibleColumns();
    el.visibleColCount.textContent = `${visibleCols.length}/${state.columns.length}`;

    // Header
    el.tableHead.innerHTML = "";
    const headTr = document.createElement("tr");

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    const startIdx = (state.page - 1) * state.pageSize;
    const pageRows = filtered.slice(startIdx, startIdx + state.pageSize);

    for (const col of visibleCols) {
      const th = document.createElement("th");
      th.className = "sortable";
      const thInner = document.createElement("div");
      thInner.className = "th-inner";
      const parts = String(col).split(/([/,])/);
      for (const p of parts) {
        thInner.appendChild(document.createTextNode(p));
        if (p === "/" || p === ",") {
          thInner.appendChild(document.createElement("wbr"));
        }
      }
      if (state.sort.column === col && state.sort.dir) {
        const arrow = document.createElement("span");
        arrow.className = "sort-arrow";
        arrow.textContent = state.sort.dir === "asc" ? "▲" : "▼";
        thInner.appendChild(arrow);
      }
      th.appendChild(thInner);
      th.addEventListener("click", () => {
        if (state.sort.column !== col) {
          state.sort = { column: col, dir: "asc" };
        } else if (state.sort.dir === "asc") {
          state.sort.dir = "desc";
        } else {
          state.sort = { column: "", dir: null };
        }
        renderTable(getFilteredRows());
      });
      headTr.appendChild(th);
    }

    const actTh = document.createElement("th");
    actTh.className = "col-actions";
    actTh.textContent = "Actions";
    headTr.appendChild(actTh);
    el.tableHead.appendChild(headTr);

    // Body
    el.tableBody.innerHTML = "";
    if (pageRows.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = visibleCols.length + 1;
      td.style.textAlign = "center";
      td.style.padding = "32px";
      td.style.color = "var(--text-muted)";
      td.textContent = "No cases match your current search or filters.";
      tr.appendChild(td);
      el.tableBody.appendChild(tr);
    } else {
      const fm = state.fieldMap;
      const frag = document.createDocumentFragment();

      for (const row of pageRows) {
        const tr = document.createElement("tr");
        if (row.modified) tr.classList.add("is-modified");

        // Data cells
        for (const col of visibleCols) {
          const td = document.createElement("td");
          const isLockedCol = isProtectedColumn(col) && !state.adminUnlocked;
          td.className = isLockedCol ? "cell-editable cell-protected" : "cell-editable";
          if (row.modifiedFields.includes(col)) td.classList.add("cell-changed");
          td.title = isLockedCol
            ? "Protected column (Admin password required to edit)"
            : "Click to edit inline";

          const val = row.data[col] ?? "";
          if (col === fm.status) {
            const kind = ExcelEngine.classifyStatus(val);
            const sel = document.createElement("select");
            sel.className = `cell-reason-select status-${kind}`;
            sel.title = "Select Reason for UI";

            if (!val) {
              const blankOpt = document.createElement("option");
              blankOpt.value = "";
              blankOpt.textContent = "-- Select --";
              sel.appendChild(blankOpt);
            }

            for (const optVal of getReasonDropdownOptions(val)) {
              const opt = document.createElement("option");
              opt.value = optVal;
              opt.textContent = optVal;
              sel.appendChild(opt);
            }

            sel.value = val;
            sel.addEventListener("change", () => {
              updateRowFields(row.id, { [col]: sel.value });
            });
            td.appendChild(sel);
          } else {
            td.textContent = val;
          }

          td.addEventListener("click", (e) => {
            if (e.target.tagName === "INPUT" || e.target.tagName === "SELECT") return;
            if (isProtectedColumn(col) && !state.adminUnlocked) {
              requireAdminUnlock(() => {
                renderTable(getFilteredRows());
                showToast("Protected columns unlocked", "success");
              });
              return;
            }
            if (col === fm.status) return;
            startInlineEdit(td, row, col);
          });

          tr.appendChild(td);
        }

        // Actions
        const actTd = document.createElement("td");
        actTd.className = "col-actions";
        const actWrap = document.createElement("div");
        actWrap.className = "row-actions";

        const btnEdit = document.createElement("button");
        btnEdit.className = "btn btn-outline btn-sm";
        btnEdit.textContent = "Update";
        btnEdit.addEventListener("click", () => openDrawerForRow(row.id));
        actWrap.appendChild(btnEdit);

        if (row.modified) {
          const btnRev = document.createElement("button");
          btnRev.className = "btn btn-ghost btn-sm";
          btnRev.title = "Revert row to original";
          btnRev.textContent = "↺";
          btnRev.addEventListener("click", () => revertRow(row.id));
          actWrap.appendChild(btnRev);
        }

        actTd.appendChild(actWrap);
        tr.appendChild(actTd);
        frag.appendChild(tr);
      }

      el.tableBody.appendChild(frag);
    }

    // Pagination footer
    const showingStart = filtered.length === 0 ? 0 : startIdx + 1;
    const showingEnd = Math.min(startIdx + pageRows.length, filtered.length);
    el.paginationInfo.textContent = `Showing ${showingStart}-${showingEnd} of ${filtered.length} cases`;
    el.pageLabel.textContent = `Page ${state.page} / ${totalPages}`;
    el.btnPrevPage.disabled = state.page <= 1;
    el.btnNextPage.disabled = state.page >= totalPages;

    el.tabCasesCount.textContent = filtered.length;
    el.casesSectionSub.textContent = filtered.length === state.rows.length
      ? `${state.rows.length} total UI cases`
      : `Filtered: ${filtered.length} of ${state.rows.length} cases`;
    el.kpiFilteredNote.textContent = filtered.length === state.rows.length
      ? "All loaded rows"
      : `${filtered.length} matching filters`;
  }

  function isStrictDateColumn(colName) {
    return colName === state.fieldMap.disposalDate || /date\s*of\s*charge/i.test(colName);
  }

  function createDateInputControl(initialVal, { colName, isInline }) {
    const wrap = document.createElement("div");
    wrap.className = "date-input-wrap";

    const textInput = document.createElement("input");
    textInput.type = "text";
    textInput.className = isInline ? "inline-editor date-text-input" : "form-control date-text-input";
    textInput.placeholder = "DD-MM-YYYY";
    textInput.maxLength = 10;
    textInput.setAttribute("inputmode", "numeric");
    textInput.setAttribute("pattern", "\\d{2}-\\d{2}-\\d{4}");
    textInput.value = ExcelEngine.normalizeToDDMMYYYY(initialVal) ?? String(initialVal ?? "");
    if (colName) textInput.setAttribute("data-col", colName);

    textInput.addEventListener("input", () => {
      const cleaned = textInput.value.replace(/[^0-9\-\/]/g, "");
      if (cleaned !== textInput.value) textInput.value = cleaned;
      // Auto-insert hyphens when typing 8 pure digits like 20012026
      if (/^\d{8}$/.test(textInput.value)) {
        textInput.value = `${textInput.value.slice(0, 2)}-${textInput.value.slice(2, 4)}-${textInput.value.slice(4)}`;
      } else if (/^\d{2}$/.test(textInput.value) && textInput.dataset.prevLen === "1") {
        textInput.value += "-";
      } else if (/^\d{2}-\d{2}$/.test(textInput.value) && textInput.dataset.prevLen === "4") {
        textInput.value += "-";
      }
      textInput.dataset.prevLen = String(textInput.value.length);
    });

    const pickerBtn = document.createElement("div");
    pickerBtn.className = "date-picker-btn";
    pickerBtn.title = "Pick date from calendar (DD-MM-YYYY)";
    pickerBtn.innerHTML = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>';

    const picker = document.createElement("input");
    picker.type = "date";
    picker.value = ExcelEngine.toISODate(textInput.value);
    picker.addEventListener("change", () => {
      const formatted = ExcelEngine.normalizeToDDMMYYYY(picker.value);
      if (formatted !== null) {
        textInput.value = formatted;
      }
    });
    pickerBtn.addEventListener("click", () => {
      picker.value = ExcelEngine.toISODate(textInput.value);
      if (typeof picker.showPicker === "function") {
        try {
          picker.showPicker();
        } catch {
          // Native fallback
        }
      }
    });
    pickerBtn.appendChild(picker);
    wrap.append(textInput, pickerBtn);

    return { wrap, textInput, picker };
  }

  function startInlineEdit(td, row, col) {
    if (td.querySelector("input")) return;
    const prevVal = row.data[col] ?? "";

    if (isStrictDateColumn(col)) {
      const { wrap, textInput, picker } = createDateInputControl(prevVal, { colName: null, isInline: true });
      td.innerHTML = "";
      td.appendChild(wrap);
      textInput.focus();
      textInput.select();

      let finished = false;
      let interactingWithPicker = false;
      picker.addEventListener("pointerdown", () => {
        interactingWithPicker = true;
      });
      picker.addEventListener("blur", () => {
        interactingWithPicker = false;
      });
      const commitDate = (save) => {
        if (finished) return;
        finished = true;
        const raw = textInput.value.trim();
        if (!save) {
          renderTable(getFilteredRows());
          return;
        }
        const norm = ExcelEngine.normalizeToDDMMYYYY(raw);
        if (norm === null) {
          showToast("Enter valid date in DD-MM-YYYY format (e.g. 20-01-2026)", "error");
          renderTable(getFilteredRows());
          return;
        }
        if (norm !== prevVal) {
          updateRowFields(row.id, { [col]: norm });
        } else {
          renderTable(getFilteredRows());
        }
      };

      picker.addEventListener("change", () => {
        interactingWithPicker = false;
        commitDate(true);
      });
      textInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          commitDate(true);
        } else if (e.key === "Escape") {
          e.preventDefault();
          commitDate(false);
        }
      });
      wrap.addEventListener("focusout", (e) => {
        if (interactingWithPicker || (e.relatedTarget && wrap.contains(e.relatedTarget))) return;
        setTimeout(() => {
          if (!finished && !interactingWithPicker && (!document.activeElement || !wrap.contains(document.activeElement))) {
            commitDate(true);
          }
        }, 160);
      });
      return;
    }

    const input = document.createElement("input");
    input.type = "text";
    input.className = "inline-editor";
    input.value = prevVal;
    if (col === state.fieldMap.status) {
      input.setAttribute("list", "statusSuggestions");
    }

    td.innerHTML = "";
    td.appendChild(input);
    input.focus();
    input.select();

    let finished = false;
    const commit = (save) => {
      if (finished) return;
      finished = true;
      const nextVal = input.value.trim();
      if (save && nextVal !== prevVal) {
        updateRowFields(row.id, { [col]: nextVal });
      } else {
        renderTable(getFilteredRows());
      }
    };

    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commit(true);
      } else if (e.key === "Escape") {
        e.preventDefault();
        commit(false);
      }
    });
    input.addEventListener("blur", () => commit(true));
  }

  function updateRowFields(rowId, patch, recordUndo = true) {
    const row = state.rows.find((r) => r.id === rowId);
    if (!row) return false;

    const normalizedPatch = {};
    for (const [k, v] of Object.entries(patch)) {
      let val = String(v ?? "").trim();
      if (isStrictDateColumn(k)) {
        const norm = ExcelEngine.normalizeToDDMMYYYY(val);
        if (norm === null) {
          showToast(`"${k}" must be a valid date in DD-MM-YYYY format`, "error");
          return false;
        }
        val = norm;
      }
      normalizedPatch[k] = val;
    }

    if (recordUndo) pushUndo();

    let changed = false;
    for (const [k, val] of Object.entries(normalizedPatch)) {
      if (row.data[k] !== val) {
        row.data[k] = val;
        changed = true;
        if (val !== row.original[k]) {
          if (!row.modifiedFields.includes(k)) row.modifiedFields.push(k);
        } else {
          row.modifiedFields = row.modifiedFields.filter((f) => f !== k);
        }
      }
    }

    if (changed) {
      row.modified = row.modifiedFields.length > 0;
      persistAndRender();
    }
    return changed;
  }

  function revertRow(rowId) {
    const row = state.rows.find((r) => r.id === rowId);
    if (!row || !row.modified) return;
    const hasProtectedMod = row.modifiedFields.some((f) => isProtectedColumn(f));
    if (hasProtectedMod && !state.adminUnlocked) {
      requireAdminUnlock(() => revertRow(rowId));
      return;
    }
    pushUndo();
    row.data = { ...row.original };
    row.modified = false;
    row.modifiedFields = [];
    persistAndRender("Row reverted to original Excel value");
  }

  // Drawer Logic
  function openDrawerForRow(rowId) {
    state.isCreatingNew = false;
    state.activeDrawerRowId = rowId;
    const row = state.rows.find((r) => r.id === rowId);
    if (!row) return;

    const fm = state.fieldMap;
    const cr = fm.crNo && row.data[fm.crNo] ? `FIR NO ${row.data[fm.crNo]}` : "Case Details";
    const ps = fm.ps && row.data[fm.ps] ? row.data[fm.ps] : state.sheetName;
    el.drawerTitle.textContent = cr;
    el.drawerSubtitle.textContent = ps;
    el.btnDrawerRevert.classList.toggle("hidden", !row.modified);
    el.btnDrawerPrev.disabled = false;
    el.btnDrawerNext.disabled = false;
    el.btnDrawerSaveNext.classList.remove("hidden");

    renderDrawerForm(row.data);
    el.drawerBackdrop.classList.remove("hidden");
  }

  function openDrawerForNewCase() {
    if (!state.adminUnlocked) {
      requireAdminUnlock(() => openDrawerForNewCase());
      return;
    }
    state.isCreatingNew = true;
    state.activeDrawerRowId = null;
    el.drawerTitle.textContent = "Add New UI Case";
    el.drawerSubtitle.textContent = "New Record";
    el.btnDrawerRevert.classList.add("hidden");
    el.btnDrawerPrev.disabled = true;
    el.btnDrawerNext.disabled = true;
    el.btnDrawerSaveNext.classList.add("hidden");

    const blank = {};
    for (const col of state.columns) blank[col] = "";
    const slCol = state.columns.find((c) => /^(sl|s\.?no)/i.test(c));
    if (slCol) blank[slCol] = String(state.rows.length + 1);

    renderDrawerForm(blank);
    el.drawerBackdrop.classList.remove("hidden");
  }

  function renderDrawerForm(data) {
    const fm = state.fieldMap;
    const statusCol = fm.status;

    el.drawerForm.innerHTML = "";
    for (const col of state.columns) {
      const group = document.createElement("div");
      group.className = "form-group";

      const isLockedCol = !state.isCreatingNew && isProtectedColumn(col) && !state.adminUnlocked;

      const label = document.createElement("label");
      label.className = "field-label";
      label.textContent = col;
      if (isLockedCol) {
        const star = document.createElement("span");
        star.className = "field-lock-star";
        star.title = "Protected field (Admin password required)";
        star.textContent = " *";
        label.appendChild(star);
      }
      group.appendChild(label);

      if (col === statusCol && !isLockedCol) {
        const sel = document.createElement("select");
        sel.className = "form-control";
        sel.setAttribute("data-col", col);

        if (!data[col]) {
          const blankOpt = document.createElement("option");
          blankOpt.value = "";
          blankOpt.textContent = "-- Select --";
          sel.appendChild(blankOpt);
        }

        for (const optVal of getReasonDropdownOptions(data[col])) {
          const opt = document.createElement("option");
          opt.value = optVal;
          opt.textContent = optVal;
          sel.appendChild(opt);
        }

        sel.value = data[col] ?? "";
        group.appendChild(sel);
        el.drawerForm.appendChild(group);
        continue;
      }

      if (isStrictDateColumn(col) && !isLockedCol) {
        const { wrap } = createDateInputControl(data[col], { colName: col, isInline: false });
        group.appendChild(wrap);
        el.drawerForm.appendChild(group);
        continue;
      }

      const isLong = /remark|reason|section|accused|detail|note|action/i.test(col) || String(data[col] || "").length > 75;
      const input = document.createElement(isLong ? "textarea" : "input");
      if (!isLong) input.type = "text";
      input.className = "form-control";
      input.value = data[col] ?? "";
      input.setAttribute("data-col", col);
      if (col === statusCol) input.setAttribute("list", "statusSuggestions");
      if (isLockedCol) {
        input.readOnly = true;
        input.title = "Click to unlock with Admin password";
        input.addEventListener("click", () => {
          const snapshot = collectDrawerFormData();
          requireAdminUnlock(() => {
            renderDrawerForm(snapshot);
            updateLockUI();
            renderTable(getFilteredRows());
            showToast("Protected columns unlocked", "success");
          });
        });
      }

      group.appendChild(input);
      el.drawerForm.appendChild(group);
    }
  }

  function collectDrawerFormData() {
    const out = {};
    el.drawerForm.querySelectorAll("[data-col]").forEach((ctrl) => {
      out[ctrl.getAttribute("data-col")] = ctrl.value.trim();
    });
    return out;
  }

  function saveDrawer(goNext = false) {
    const formData = collectDrawerFormData();
    for (const [col, val] of Object.entries(formData)) {
      if (isStrictDateColumn(col) && val !== "") {
        const norm = ExcelEngine.normalizeToDDMMYYYY(val);
        if (norm === null) {
          showToast("Enter valid date in DD-MM-YYYY format (e.g. 20-01-2026)", "error");
          const ctrl = el.drawerForm.querySelector(`[data-col="${CSS.escape(col)}"]`);
          if (ctrl) ctrl.focus();
          return;
        }
        formData[col] = norm;
      }
    }
    if (state.isCreatingNew) {
      pushUndo();
      state.rows.unshift({
        id: uid(),
        data: formData,
        original: { ...formData },
        modified: true,
        modifiedFields: [...state.columns]
      });
      closeDrawer();
      persistAndRender("New case added");
      return;
    }

    const patch = {};
    for (const [col, val] of Object.entries(formData)) {
      if (!isProtectedColumn(col) || state.adminUnlocked) {
        patch[col] = val;
      }
    }
    updateRowFields(state.activeDrawerRowId, patch);
    showToast("Case updated", "success");
    if (goNext) {
      navigateDrawer(1);
    } else {
      closeDrawer();
    }
  }

  function navigateDrawer(delta) {
    const filtered = getFilteredRows();
    const idx = filtered.findIndex((r) => r.id === state.activeDrawerRowId);
    if (idx === -1) return;
    const target = filtered[idx + delta];
    if (!target) {
      showToast(delta > 0 ? "Reached end of filtered list" : "Already at first case");
      return;
    }
    openDrawerForRow(target.id);
  }

  function closeDrawer() {
    el.drawerBackdrop.classList.add("hidden");
    state.activeDrawerRowId = null;
    state.isCreatingNew = false;
  }

  // Import Modal Logic
  async function handleFileSelected(file) {
    if (!file) return;
    try {
      const workbook = await ExcelEngine.readWorkbookFile(file);
      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        showToast("No worksheets found in this file", "error");
        return;
      }
      state.pendingWorkbook = workbook;
      state.pendingFileName = file.name;
      el.importFileName.textContent = file.name;

      el.importSheetSelect.innerHTML = "";
      for (const name of workbook.SheetNames) {
        const opt = document.createElement("option");
        opt.value = name;
        opt.textContent = name;
        el.importSheetSelect.appendChild(opt);
      }
      el.importModeSelect.value = state.rows.length > 0 ? "merge" : "replace";
      renderImportPreview();
      el.importModalBackdrop.classList.remove("hidden");
    } catch (err) {
      showToast("Failed to read Excel file: " + err.message, "error");
    }
  }

  function renderImportPreview() {
    if (!state.pendingWorkbook) return;
    const sheetName = el.importSheetSelect.value;
    const parsed = ExcelEngine.parseWorksheet(state.pendingWorkbook, sheetName);
    el.importPreviewMeta.textContent = `${parsed.rows.length} rows • ${parsed.columns.length} columns detected`;

    el.importPreviewTable.innerHTML = "";
    if (parsed.columns.length === 0) {
      el.importPreviewTable.innerHTML = '<div style="padding:14px;color:var(--text-muted)">Empty worksheet</div>';
      return;
    }
    const table = document.createElement("table");
    const thead = document.createElement("thead");
    const htr = document.createElement("tr");
    for (const c of parsed.columns) {
      const th = document.createElement("th");
      th.textContent = c;
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (const r of parsed.rows.slice(0, 5)) {
      const tr = document.createElement("tr");
      for (const c of parsed.columns) {
        const td = document.createElement("td");
        td.textContent = r[c] || "";
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    el.importPreviewTable.appendChild(table);
  }

  function confirmImport() {
    if (!state.pendingWorkbook) return;
    const sheetName = el.importSheetSelect.value;
    const parsed = ExcelEngine.parseWorksheet(state.pendingWorkbook, sheetName);
    if (parsed.columns.length === 0) {
      showToast("Selected sheet has no headers/data", "error");
      return;
    }
    loadDataset({
      fileName: state.pendingFileName,
      sheetName,
      columns: parsed.columns,
      rows: parsed.rows,
      mode: el.importModeSelect.value
    });
    closeImportModal();
    showToast(`Imported ${parsed.rows.length} cases from ${state.pendingFileName}. Click "Publish List" to share with all users.`, "success");
    openPublishModal();
  }

  function closeImportModal() {
    el.importModalBackdrop.classList.add("hidden");
    state.pendingWorkbook = null;
    state.pendingFileName = "";
    el.excelFileInput.value = "";
  }

  // Export Logic
  function handleExport(mode = "all") {
    if (mode === "template") {
      ExcelEngine.downloadBlankTemplate();
      showToast("Downloaded UI_Cases_Template.xlsx", "success");
      return;
    }
    if (state.rows.length === 0) return;

    const baseName = (state.fileName || "UI_Cases").replace(/\.(xlsx|xls|csv)$/i, "");
    const dateTag = new Date().toISOString().slice(0, 10);

    if (mode === "csv") {
      const rows = getFilteredRows();
      ExcelEngine.exportToCSV({
        fileName: `${baseName}_updated_${dateTag}.csv`,
        columns: state.columns,
        rows
      });
      showToast(`Exported ${rows.length} cases to CSV`, "success");
      return;
    }

    let rowsToExport = state.rows;
    let suffix = "updated";
    let includeSummary = false;
    if (mode === "filtered") {
      rowsToExport = getFilteredRows();
      suffix = "filtered";
    } else if (mode === "modified") {
      rowsToExport = state.rows.filter((r) => r.modified);
      suffix = "modified_only";
      if (rowsToExport.length === 0) {
        showToast("No modified rows to export yet", "error");
        return;
      }
    } else if (mode === "all_summary") {
      includeSummary = true;
      suffix = "with_summary";
    }

    ExcelEngine.exportToExcel({
      fileName: `${baseName}_${suffix}_${dateTag}.xlsx`,
      sheetName: state.sheetName || "UI Cases",
      columns: state.columns,
      rows: rowsToExport,
      fieldMap: state.fieldMap,
      includeSummary
    });
    showToast(`Exported ${rowsToExport.length} cases to Excel (.xlsx)`, "success");
  }

  // Summary Modal
  function openSummaryModal() {
    const fm = state.fieldMap;
    el.summaryModalBody.innerHTML = "";
    const grid = document.createElement("div");
    grid.className = "summary-grid";

    const buildPanel = (title, mapEntries, onRowClick) => {
      const panel = document.createElement("div");
      panel.className = "summary-panel";
      const h4 = document.createElement("h4");
      h4.textContent = title;
      panel.appendChild(h4);

      const list = document.createElement("div");
      list.className = "summary-list";
      if (mapEntries.length === 0) {
        const empty = document.createElement("div");
        empty.className = "summary-row";
        empty.textContent = "No matching column detected";
        list.appendChild(empty);
      } else {
        for (const [label, count] of mapEntries) {
          const row = document.createElement("div");
          row.className = "summary-row";
          const nameSpan = document.createElement("span");
          nameSpan.textContent = label;
          const cntSpan = document.createElement("span");
          cntSpan.className = "summary-count";
          cntSpan.textContent = count;
          row.append(nameSpan, cntSpan);
          if (onRowClick) row.addEventListener("click", () => onRowClick(label));
          list.appendChild(row);
        }
      }
      panel.appendChild(list);
      return panel;
    };

    const countBy = (colName) => {
      if (!colName) return [];
      const m = new Map();
      for (const r of state.rows) {
        const val = r.data[colName] || "(Blank)";
        m.set(val, (m.get(val) || 0) + 1);
      }
      return [...m.entries()].sort((a, b) => b[1] - a[1]);
    };

    grid.appendChild(
      buildPanel("Reason for UI Breakdown (click to filter)", countBy(fm.status), (val) => {
        if (val !== "(Blank)" && fm.status) {
          state.filters.status = val;
          el.filterStatus.value = val;
          state.page = 1;
          el.summaryModalBackdrop.classList.add("hidden");
          renderAll();
        }
      })
    );

    grid.appendChild(
      buildPanel("Police Station Breakdown (click to filter)", countBy(fm.ps), (val) => {
        if (val !== "(Blank)" && fm.ps) {
          state.filters.ps = val;
          el.filterPS.value = val;
          state.page = 1;
          el.summaryModalBackdrop.classList.add("hidden");
          renderAll();
        }
      })
    );

    if (fm.year) {
      grid.appendChild(
        buildPanel("Year Breakdown (click to filter)", countBy(fm.year), (val) => {
          if (val !== "(Blank)") {
            state.filters.year = val;
            el.filterYear.value = val;
            state.page = 1;
            el.summaryModalBackdrop.classList.add("hidden");
            renderAll();
          }
        })
      );
    }

    if (fm.crimeHead) {
      grid.appendChild(
        buildPanel("Crime Head Breakdown (click to filter)", countBy(fm.crimeHead), (val) => {
          if (val !== "(Blank)") {
            state.filters.crimeHead = val;
            el.filterCrimeHead.value = val;
            state.page = 1;
            el.summaryModalBackdrop.classList.add("hidden");
            renderAll();
          }
        })
      );
    }

    el.summaryModalBody.appendChild(grid);
    el.summaryModalBackdrop.classList.remove("hidden");
  }

  // Utility Modals (Add Column / Manage Columns)
  function openAddColumnModal() {
    if (!state.adminUnlocked) {
      requireAdminUnlock(() => openAddColumnModal());
      return;
    }
    el.utilityModalTitle.textContent = "Add New Column";
    el.utilityModalBody.innerHTML = `
      <div class="form-group">
        <label class="field-label" for="newColNameInput">Column Name</label>
        <input id="newColNameInput" class="form-control" type="text" placeholder="e.g., SP Review Remarks, Action Taken, Court No" />
      </div>
      <div class="form-group">
        <label class="field-label" for="newColDefaultInput">Default Value (optional)</label>
        <input id="newColDefaultInput" class="form-control" type="text" placeholder="Leave empty for blank cells" />
      </div>
    `;
    el.utilityModalFooter.innerHTML = "";
    const btnCancel = document.createElement("button");
    btnCancel.className = "btn btn-outline";
    btnCancel.textContent = "Cancel";
    btnCancel.addEventListener("click", () => el.utilityModalBackdrop.classList.add("hidden"));

    const btnAdd = document.createElement("button");
    btnAdd.className = "btn btn-primary";
    btnAdd.textContent = "Add Column";
    btnAdd.addEventListener("click", () => {
      const name = document.getElementById("newColNameInput").value.trim();
      const def = document.getElementById("newColDefaultInput").value.trim();
      if (!name) return showToast("Enter a column name", "error");
      if (state.columns.includes(name)) return showToast("Column already exists", "error");

      pushUndo();
      state.columns.push(name);
      for (const r of state.rows) {
        r.data[name] = def;
        r.original[name] = "";
        if (def !== "") {
          r.modified = true;
          r.modifiedFields.push(name);
        }
      }
      state.fieldMap = ExcelEngine.detectFieldMap(state.columns);
      el.utilityModalBackdrop.classList.add("hidden");
      persistAndRender(`Added column "${name}"`);
    });

    el.utilityModalFooter.append(btnCancel, btnAdd);
    el.utilityModalBackdrop.classList.remove("hidden");
    setTimeout(() => document.getElementById("newColNameInput").focus(), 50);
  }

  function openManageColumnsModal() {
    el.utilityModalTitle.textContent = "Show / Hide Columns";
    el.utilityModalBody.innerHTML = '<p style="margin:0;font-size:12px;color:var(--text-muted)">Hidden columns are still preserved during Excel export.</p>';

    const list = document.createElement("div");
    list.className = "col-checklist";
    for (const col of state.columns) {
      const label = document.createElement("label");
      label.className = "col-check-item";
      const span = document.createElement("span");
      span.textContent = col;
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = !state.hiddenColumns.has(col);
      cb.addEventListener("change", () => {
        if (cb.checked) state.hiddenColumns.delete(col);
        else state.hiddenColumns.add(col);
        scheduleSave();
        renderTable(getFilteredRows());
      });
      label.append(span, cb);
      list.appendChild(label);
    }
    el.utilityModalBody.appendChild(list);

    el.utilityModalFooter.innerHTML = "";
    const btnShowAll = document.createElement("button");
    btnShowAll.className = "btn btn-outline";
    btnShowAll.textContent = "Show All";
    btnShowAll.addEventListener("click", () => {
      state.hiddenColumns.clear();
      el.utilityModalBackdrop.classList.add("hidden");
      persistAndRender();
    });
    const btnDone = document.createElement("button");
    btnDone.className = "btn btn-primary";
    btnDone.textContent = "Done";
    btnDone.addEventListener("click", () => el.utilityModalBackdrop.classList.add("hidden"));
    el.utilityModalFooter.append(btnShowAll, btnDone);
    el.utilityModalBackdrop.classList.remove("hidden");
  }

  // Event Wiring
  function bindEvents() {
    el.btnThemeToggle.addEventListener("click", () => {
      const curr = document.documentElement.getAttribute("data-theme");
      applyTheme(curr === "dark" ? "light" : "dark");
    });

    el.btnImportExcel.addEventListener("click", () => {
      requireAdminUnlock(() => {
        updateLockUI();
        if (state.rows.length > 0) renderTable(getFilteredRows());
        el.excelFileInput.click();
      });
    });
    el.btnEmptyImport.addEventListener("click", () => {
      requireAdminUnlock(() => {
        updateLockUI();
        el.excelFileInput.click();
      });
    });
    el.excelFileInput.addEventListener("change", (e) => {
      if (e.target.files[0]) handleFileSelected(e.target.files[0]);
    });

    // Drag and Drop on Dropzone and Whole Window (Admin only)
    ["dragenter", "dragover"].forEach((evt) => {
      el.dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        el.dropzone.classList.add("dragover");
      });
    });
    ["dragleave", "drop"].forEach((evt) => {
      el.dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        el.dropzone.classList.remove("dragover");
      });
    });
    document.body.addEventListener("dragover", (e) => e.preventDefault());
    document.body.addEventListener("drop", (e) => {
      e.preventDefault();
      if (!isPortalLoggedIn()) return;
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file && /\.(xlsx|xls|csv)$/i.test(file.name)) {
        requireAdminUnlock(() => {
          updateLockUI();
          if (state.rows.length > 0) renderTable(getFilteredRows());
          handleFileSelected(file);
        });
      }
    });

    el.btnDownloadTemplate.addEventListener("click", () => {
      ExcelEngine.downloadBlankTemplate();
      showToast("Downloaded UI_Cases_Template.xlsx", "success");
    });

    el.btnLoadDemo.addEventListener("click", () => {
      const demo = ExcelEngine.getDemoDataset();
      loadDataset({
        fileName: demo.fileName,
        sheetName: demo.sheetName,
        columns: demo.columns,
        rows: demo.rows,
        mode: "replace"
      });
      showToast("Loaded sample UI Cases dataset", "success");
    });

    // Direct Excel Export
    el.btnExportExcel.addEventListener("click", () => handleExport("all"));

    // Import Modal
    el.importSheetSelect.addEventListener("change", renderImportPreview);
    el.btnCloseImportModal.addEventListener("click", closeImportModal);
    el.btnCancelImport.addEventListener("click", closeImportModal);
    el.btnConfirmImport.addEventListener("click", confirmImport);

    // View Switcher Tabs
    document.querySelectorAll(".view-tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        setActiveView(tab.getAttribute("data-view"));
      });
    });

    el.reasonPsScope.addEventListener("change", renderReasonPsMatrix);
    el.reasonPsHideZero.addEventListener("change", renderReasonPsMatrix);
    el.btnExportReasonPs.addEventListener("click", exportReasonPsMatrix);

    // KPI Click Filter
    document.querySelectorAll("[data-kpi-filter]").forEach((card) => {
      card.addEventListener("click", () => {
        const mode = card.getAttribute("data-kpi-filter");
        state.filters.kpiMode = state.filters.kpiMode === mode ? "all" : mode;
        state.page = 1;
        if (state.activeView === "dashboard") setActiveView("cases");
        renderAll();
      });
    });

    // Filters
    el.searchInput.addEventListener("input", () => {
      state.filters.search = el.searchInput.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterPS.addEventListener("change", () => {
      state.filters.ps = el.filterPS.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterYear.addEventListener("change", () => {
      state.filters.year = el.filterYear.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterCrimeHead.addEventListener("change", () => {
      state.filters.crimeHead = el.filterCrimeHead.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterStatus.addEventListener("change", () => {
      state.filters.status = el.filterStatus.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterAge.addEventListener("change", () => {
      state.filters.age = el.filterAge.value;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.filterModifiedOnly.addEventListener("change", () => {
      state.filters.modifiedOnly = el.filterModifiedOnly.checked;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.btnResetFilters.addEventListener("click", () => {
      resetFiltersState();
      state.page = 1;
      renderAll();
    });

    // Pagination
    el.pageSizeSelect.addEventListener("change", () => {
      state.pageSize = Number(el.pageSizeSelect.value) || 50;
      state.page = 1;
      renderTable(getFilteredRows());
    });
    el.btnPrevPage.addEventListener("click", () => {
      if (state.page > 1) {
        state.page--;
        renderTable(getFilteredRows());
      }
    });
    el.btnNextPage.addEventListener("click", () => {
      state.page++;
      renderTable(getFilteredRows());
    });

    // Workspace Actions
    el.btnAddCase.addEventListener("click", openDrawerForNewCase);
    el.btnAddColumn.addEventListener("click", openAddColumnModal);
    el.btnManageColumns.addEventListener("click", openManageColumnsModal);
    el.btnUndo.addEventListener("click", undoLastAction);

    // Drawer
    el.btnCloseDrawer.addEventListener("click", closeDrawer);
    el.btnDrawerCancel.addEventListener("click", closeDrawer);
    el.btnDrawerSave.addEventListener("click", () => saveDrawer(false));
    el.btnDrawerSaveNext.addEventListener("click", () => saveDrawer(true));
    el.btnDrawerPrev.addEventListener("click", () => navigateDrawer(-1));
    el.btnDrawerNext.addEventListener("click", () => navigateDrawer(1));
    el.btnDrawerRevert.addEventListener("click", () => {
      if (state.activeDrawerRowId) {
        revertRow(state.activeDrawerRowId);
        openDrawerForRow(state.activeDrawerRowId);
      }
    });
    el.drawerBackdrop.addEventListener("click", (e) => {
      if (e.target === el.drawerBackdrop) closeDrawer();
    });

    // Summary Modal
    el.btnSummaryModal.addEventListener("click", openSummaryModal);
    el.btnCloseSummaryModal.addEventListener("click", () => el.summaryModalBackdrop.classList.add("hidden"));
    el.btnCloseSummaryBtn.addEventListener("click", () => el.summaryModalBackdrop.classList.add("hidden"));
    el.btnExportSummaryExcel.addEventListener("click", () => handleExport("all_summary"));

    // Utility Modal
    el.btnCloseUtilityModal.addEventListener("click", () => el.utilityModalBackdrop.classList.add("hidden"));

    // Publish & Sync Events
    el.btnPublishList.addEventListener("click", openPublishModal);
    el.btnClosePublishModal.addEventListener("click", closePublishModal);
    el.btnCancelPublish.addEventListener("click", closePublishModal);
    el.btnApplySyncUpdate.addEventListener("click", () => {
      if (!state.pendingRemoteUpdate) return;
      loadDataset({ ...state.pendingRemoteUpdate, mode: "replace" });
      state.pendingRemoteUpdate = null;
      el.syncBanner.classList.add("hidden");
      showToast("Loaded latest list published by Admin", "success");
    });
    el.btnDownloadPublishedJson.addEventListener("click", () => {
      const payload = buildPublishPayload();
      const blob = new Blob([JSON.stringify(payload)], { type: "application/json;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "ui_cases.json";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast("Downloaded ui_cases.json (upload to data/ui_cases.json in GitHub)", "success");
    });
    el.publishForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const token = el.githubTokenInput.value.trim();
      if (!token) {
        el.publishErrorMsg.textContent = "Enter your GitHub Token (or click Download JSON).";
        el.publishErrorMsg.classList.remove("hidden");
        return;
      }
      el.publishErrorMsg.classList.add("hidden");
      el.btnConfirmPublish.disabled = true;
      el.btnConfirmPublish.textContent = "Publishing...";
      try {
        const payload = buildPublishPayload();
        await publishToGitHub(token, payload);
        if (el.rememberTokenCb.checked) {
          localStorage.setItem(GH_TOKEN_STORAGE_KEY, token);
        } else {
          localStorage.removeItem(GH_TOKEN_STORAGE_KEY);
        }
        state.publishedAt = payload.publishedAt;
        scheduleSave();
        closePublishModal();
        showToast("Published! Everyone opening the link will see this list.", "success");
      } catch (err) {
        el.publishErrorMsg.textContent = err.message || "Failed to publish to GitHub.";
        el.publishErrorMsg.classList.remove("hidden");
      } finally {
        el.btnConfirmPublish.disabled = false;
        el.btnConfirmPublish.textContent = "Publish Live";
      }
    });

    // Password Modal
    el.btnClosePasswordModal.addEventListener("click", closePasswordModal);
    el.btnCancelPassword.addEventListener("click", closePasswordModal);
    el.passwordModalForm.addEventListener("submit", (e) => {
      e.preventDefault();
      if (el.adminPasswordInput.value === ADMIN_PASSWORD) {
        const cb = state.pendingUnlockCallback;
        state.adminUnlocked = true;
        closePasswordModal();
        updateLockUI();
        if (cb) cb();
      } else {
        el.passwordErrorMsg.classList.remove("hidden");
        el.adminPasswordInput.select();
      }
    });
    // Portal Login & Logout
    el.loginForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const user = el.loginUserInput.value.trim();
      const pass = el.loginPassInput.value;
      if (user === PORTAL_USER && pass === PORTAL_PASS) {
        sessionStorage.setItem(AUTH_STORAGE_KEY, PORTAL_USER);
        el.loginErrorMsg.classList.add("hidden");
        el.loginPassInput.value = "";
        await enterPortal();
      } else {
        el.loginErrorMsg.classList.remove("hidden");
        el.loginPassInput.select();
      }
    });

    el.btnLogout.addEventListener("click", () => {
      sessionStorage.removeItem(AUTH_STORAGE_KEY);
      state.adminUnlocked = false;
      updateLockUI();
      el.appShell.classList.add("hidden");
      el.loginScreen.classList.remove("hidden");
      el.loginUserInput.value = "";
      el.loginPassInput.value = "";
      el.loginErrorMsg.classList.add("hidden");
      el.loginUserInput.focus();
    });
  }

  function isPortalLoggedIn() {
    return sessionStorage.getItem(AUTH_STORAGE_KEY) === PORTAL_USER;
  }

  function buildPublishPayload() {
    const publishedAt = new Date().toISOString();
    return {
      fileName: state.fileName || "UI_Cases.xlsx",
      sheetName: state.sheetName || "UI Cases",
      columns: state.columns,
      rows: state.rows.map((r) => {
        const obj = {};
        for (const c of state.columns) obj[c] = r.data[c] ?? "";
        return obj;
      }),
      publishedAt
    };
  }

  function encodeUtf8Base64(str) {
    const bytes = new TextEncoder().encode(str);
    let binary = "";
    const chunkSize = 0x8000;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
    }
    return btoa(binary);
  }

  function openPublishModal() {
    if (state.rows.length === 0) return;
    if (!state.adminUnlocked) {
      requireAdminUnlock(() => openPublishModal());
      return;
    }
    el.publishSummaryText.textContent = `${state.fileName} • ${state.rows.length} cases (${state.columns.length} columns)`;
    el.githubTokenInput.value = localStorage.getItem(GH_TOKEN_STORAGE_KEY) || "";
    el.publishErrorMsg.classList.add("hidden");
    el.publishModalBackdrop.classList.remove("hidden");
  }

  function closePublishModal() {
    el.publishModalBackdrop.classList.add("hidden");
    el.publishErrorMsg.classList.add("hidden");
  }

  async function publishToGitHub(token, payload) {
    const apiUrl = `https://api.github.com/repos/${GH_OWNER}/${GH_REPO}/contents/${GH_DATA_PATH}`;
    const headers = {
      Accept: "application/vnd.github+json",
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json"
    };

    let existingSha = null;
    const getRes = await fetch(`${apiUrl}?ref=${GH_BRANCH}`, { headers });
    if (getRes.ok) {
      const info = await getRes.json();
      existingSha = info.sha;
    } else if (getRes.status !== 404) {
      const errData = await getRes.json().catch(() => ({}));
      throw new Error(errData.message || `GitHub check failed (${getRes.status})`);
    }

    const jsonText = JSON.stringify(payload);
    const body = {
      message: `Publish UI Cases list (${payload.rows.length} cases)`,
      content: encodeUtf8Base64(jsonText),
      branch: GH_BRANCH
    };
    if (existingSha) body.sha = existingSha;

    const putRes = await fetch(apiUrl, {
      method: "PUT",
      headers,
      body: JSON.stringify(body)
    });
    if (!putRes.ok) {
      const errData = await putRes.json().catch(() => ({}));
      throw new Error(errData.message || `Publish failed (${putRes.status})`);
    }
  }

  async function tryFetchPublishedDataset() {
    const bust = Date.now();
    // 1. Check published JSON from Admin
    try {
      const res = await fetch(`${GH_DATA_PATH}?t=${bust}`, { cache: "no-store" });
      if (res.ok) {
        const json = await res.json();
        if (json && Array.isArray(json.columns) && json.columns.length > 0 && Array.isArray(json.rows)) {
          return {
            fileName: json.fileName || "Published_UI_Cases.xlsx",
            sheetName: json.sheetName || "UI Cases",
            columns: json.columns.filter((c) => !/^last\s*(updated|udate)$/i.test(c)),
            rows: json.rows,
            publishedAt: json.publishedAt || ""
          };
        }
      }
    } catch {
      // Ignore if not published yet
    }

    // 2. Fallback: check raw Excel file committed in repo
    const excelCandidates = ["ui_cases.xlsx", "data/ui_cases.xlsx"];
    for (const url of excelCandidates) {
      try {
        const res = await fetch(`${url}?t=${bust}`, { cache: "no-store" });
        if (!res.ok) continue;
        const buf = await res.arrayBuffer();
        const wb = ExcelEngine.readWorkbookBuffer(buf);
        if (wb.SheetNames && wb.SheetNames.length > 0) {
          const sheetName = wb.SheetNames[0];
          const parsed = ExcelEngine.parseWorksheet(wb, sheetName);
          if (parsed.columns.length > 0) {
            return {
              fileName: url.split("/").pop(),
              sheetName,
              columns: parsed.columns,
              rows: parsed.rows,
              publishedAt: res.headers.get("last-modified") || "repo-excel"
            };
          }
        }
      } catch {
        // Ignore if not present
      }
    }
    return null;
  }

  let portalDataInitialized = false;
  async function enterPortal() {
    el.loginScreen.classList.add("hidden");
    el.appShell.classList.remove("hidden");
    if (portalDataInitialized) {
      renderAll();
      return;
    }
    portalDataInitialized = true;

    const [saved, repoData] = await Promise.all([CasesDB.load(), tryFetchPublishedDataset()]);
    const isStaleSample =
      saved &&
      saved.fileName === "Sample_UI_Cases_2026.xlsx" &&
      (saved.columns.includes("Last Updated") ||
        saved.columns.includes("Target Date") ||
        saved.columns.includes("Sl.No") ||
        saved.columns.length !== ExcelEngine.STANDARD_COLUMNS.length ||
        saved.rows.some((r) => ["RFSL", "Pending Documents", "Other Department", "Pending Arrest", "Charged"].includes(r.data["Reason for UI"])));

    const hasValidSaved = saved && !isStaleSample && Array.isArray(saved.columns) && saved.columns.length > 0;

    if (repoData) {
      const isSavedDemoOnly = hasValidSaved && saved.fileName === "Sample_UI_Cases_2026.xlsx";
      const hasNewerPublished = !hasValidSaved || isSavedDemoOnly || (repoData.publishedAt && repoData.publishedAt !== (saved.publishedAt || ""));
      const hasLocalEdits = hasValidSaved && !isSavedDemoOnly && (saved.rows || []).some((r) => r.modified);

      if (hasNewerPublished && !hasLocalEdits) {
        loadDataset({ ...repoData, mode: "replace" });
        state.undoStack = [];
        el.btnUndo.disabled = true;
        return;
      }

      if (hasNewerPublished && hasLocalEdits) {
        state.pendingRemoteUpdate = repoData;
        el.syncBanner.classList.remove("hidden");
      }
    }

    if (hasValidSaved) {
      const removedCols = new Set(saved.columns.filter((c) => /^last\s*(updated|udate)$/i.test(c)));
      state.fileName = saved.fileName || "Saved_UI_Cases.xlsx";
      state.sheetName = saved.sheetName || "UI Cases";
      state.publishedAt = saved.publishedAt || "";
      state.columns = saved.columns.filter((c) => !removedCols.has(c));
      state.hiddenColumns = new Set((saved.hiddenColumns || []).filter((c) => !removedCols.has(c)));
      state.rows = (saved.rows || []).map((r) => {
        if (removedCols.size === 0) return r;
        const data = { ...r.data };
        const original = { ...r.original };
        for (const rc of removedCols) {
          delete data[rc];
          delete original[rc];
        }
        const modifiedFields = (r.modifiedFields || []).filter((f) => !removedCols.has(f));
        return { ...r, data, original, modifiedFields, modified: modifiedFields.length > 0 };
      });
      state.fieldMap = ExcelEngine.detectFieldMap(state.columns);
      if (removedCols.size > 0) scheduleSave();
      renderAll();
      return;
    }

    const demo = ExcelEngine.getDemoDataset();
    loadDataset({
      fileName: demo.fileName,
      sheetName: demo.sheetName,
      columns: demo.columns,
      rows: demo.rows,
      mode: "replace"
    });
    state.undoStack = [];
    el.btnUndo.disabled = true;
  }

  async function init() {
    initTheme();
    bindEvents();

    if (isPortalLoggedIn()) {
      await enterPortal();
    } else {
      el.appShell.classList.add("hidden");
      el.loginScreen.classList.remove("hidden");
      setTimeout(() => el.loginUserInput.focus(), 40);
    }
  }

  init();
})();
