(function () {
  "use strict";

  const Core = window.GradeCore;
  const Xlsx = window.XlsxIO;
  if (!Core) {
    console.error("Không thể tải GradeCore.");
    return;
  }
  if (!window.GRADE_DATA || !window.GRADE_DATA.units) {
    console.error("Không thể tải dữ liệu điểm học phần từ data.js.");
    return;
  }

  const MAX_HISTORY = 35;

  const resolved = Core.resolveActiveData(window.GRADE_DATA);

  const state = {
    data: resolved.data,
    fileData: resolved.fileData,
    fileHash: resolved.fileHash,
    currentHash: Core.computeDataHash(resolved.data),
    publishedPending: resolved.publishedPending,
    publishedHash: resolved.publishedPending ? Core.computeDataHash(resolved.data) : null,
    publishedAt: resolved.publishedAt || null,
    savedAt: resolved.savedAt || null,
    draftSaveFailed: false,
    staleDraft: resolved.hasStaleDraft ? resolved.staleDraft : null,

    activeUnit: Object.keys(resolved.data.units)[0] || "",
    activeTab: "grades",
    gradeGroup: "primary",
    filterQuery: "",
    filterTier: "all",

    undoStack: [],
    redoStack: [],

    editingStudent: null, // { mode: "add"|"edit", unitKey, studentIndex }
    studentAddMode: "single", // "single"|"bulk"
    bulkPreview: null,
    pendingImportData: null,
    pendingImportSource: null, // "file" | "github"
    xlsxImport: null, // { fileName, fileSize, parsed, unitMappings, customKeys, plan }
    confirmAction: null, // { onConfirm, expectedText }
    remoteSha: null,
    remoteShaTarget: null,
    isPublishing: false,
  };

  // ==================== DOM REFERENCES ====================
  const el = {
    kicker: document.getElementById("admin-kicker"),
    adminFooterDesc: document.getElementById("admin-footer-desc"),
    syncPill: document.getElementById("sync-status-pill"),
    syncText: document.getElementById("sync-status-text"),
    undoBtn: document.getElementById("undo-btn"),
    redoBtn: document.getElementById("redo-btn"),
    quickPublishBtn: document.getElementById("quick-publish-btn"),
    publishTabDot: document.getElementById("publish-tab-dot"),

    staleBanner: document.getElementById("stale-draft-banner"),
    useFileDataBtn: document.getElementById("use-file-data-btn"),
    restoreStaleDraftBtn: document.getElementById("restore-stale-draft-btn"),

    unitTabs: document.getElementById("unit-tabs"),
    unitKpiGrid: document.getElementById("unit-kpi-grid"),
    gotoAddUnitBtn: document.getElementById("goto-add-unit-btn"),

    workspaceTabs: Array.from(document.querySelectorAll(".workspace-tab")),
    panels: {
      grades: document.getElementById("panel-grades"),
      subjects: document.getElementById("panel-subjects"),
      units: document.getElementById("panel-units"),
      publish: document.getElementById("panel-publish"),
    },

    // Tab 1: Grades
    studentFilterInput: document.getElementById("student-filter-input"),
    tierFilterSelect: document.getElementById("tier-filter-select"),
    groupPrimaryBtn: document.getElementById("group-primary-btn"),
    groupSecondaryBtn: document.getElementById("group-secondary-btn"),
    addStudentBtn: document.getElementById("add-student-btn"),
    bulkScoreBtn: document.getElementById("bulk-score-btn"),
    importXlsxBtn: document.getElementById("import-xlsx-btn"),
    exportCsvBtn: document.getElementById("export-csv-btn"),
    filterCountLabel: document.getElementById("filter-count-label"),
    gradeMatrixWrap: document.getElementById("grade-matrix-wrap"),

    // Tab 2: Subjects
    subjPrimaryUnitLabel: document.getElementById("subj-primary-unit-label"),
    subjPrimaryCreditPill: document.getElementById("subj-primary-credit-pill"),
    addPrimarySubjectForm: document.getElementById("add-primary-subject-form"),
    newPrimaryCode: document.getElementById("new-primary-code"),
    newPrimaryCredit: document.getElementById("new-primary-credit"),
    newPrimaryAllUnits: document.getElementById("new-primary-all-units"),
    primarySubjectsList: document.getElementById("primary-subjects-list"),

    subjSecondaryUnitLabel: document.getElementById("subj-secondary-unit-label"),
    subjSecondaryCountPill: document.getElementById("subj-secondary-count-pill"),
    addSecondarySubjectForm: document.getElementById("add-secondary-subject-form"),
    newSecondaryCode: document.getElementById("new-secondary-code"),
    newSecondaryAllUnits: document.getElementById("new-secondary-all-units"),
    secondarySubjectsList: document.getElementById("secondary-subjects-list"),

    // Tab 3: Units & Meta
    metaForm: document.getElementById("meta-form"),
    metaClassUnit: document.getElementById("meta-class-unit"),
    metaYear: document.getElementById("meta-year"),
    addUnitForm: document.getElementById("add-unit-form"),
    newUnitKey: document.getElementById("new-unit-key"),
    newUnitTitle: document.getElementById("new-unit-title"),
    newUnitCopyFrom: document.getElementById("new-unit-copy-from"),
    unitsManagementList: document.getElementById("units-management-list"),

    // Tab 4: Publish & Backup
    ghForm: document.getElementById("github-publish-form"),
    ghOwner: document.getElementById("gh-owner"),
    ghRepo: document.getElementById("gh-repo"),
    ghBranch: document.getElementById("gh-branch"),
    ghPath: document.getElementById("gh-path"),
    ghToken: document.getElementById("gh-token"),
    ghRememberToken: document.getElementById("gh-remember-token"),
    ghCommitMsg: document.getElementById("gh-commit-msg"),
    toggleTokenVisBtn: document.getElementById("toggle-token-vis-btn"),
    clearTokenBtn: document.getElementById("clear-token-btn"),
    ghPublishBtn: document.getElementById("gh-publish-btn"),
    ghPullBtn: document.getElementById("gh-pull-btn"),
    ghTestBtn: document.getElementById("gh-test-btn"),
    ghStatusBox: document.getElementById("gh-status-box"),

    downloadDataJsBtn: document.getElementById("download-datajs-btn"),
    downloadXlsxBtn: document.getElementById("download-xlsx-btn"),
    copyDataJsBtn: document.getElementById("copy-datajs-btn"),
    downloadJsonBtn: document.getElementById("download-json-btn"),
    publishImportXlsxBtn: document.getElementById("publish-import-xlsx-btn"),
    importFileInput: document.getElementById("import-file-input"),
    draftInfoText: document.getElementById("draft-info-text"),
    resetDraftBtn: document.getElementById("reset-draft-btn"),

    // Student Modal
    studentModal: document.getElementById("student-modal"),
    studentModalTitle: document.getElementById("student-modal-title"),
    studentAddModeBar: document.getElementById("student-add-mode-bar"),
    modeSingleBtn: document.getElementById("mode-single-btn"),
    modeBulkBtn: document.getElementById("mode-bulk-btn"),
    studentSingleForm: document.getElementById("student-single-form"),
    studentModalName: document.getElementById("student-modal-name"),
    studentDupWarning: document.getElementById("student-dup-warning"),
    studentModalAliases: document.getElementById("student-modal-aliases"),
    studentTransferRow: document.getElementById("student-transfer-row"),
    studentModalUnit: document.getElementById("student-modal-unit"),
    studentTransferWarning: document.getElementById("student-transfer-warning"),
    studentModalGpa: document.getElementById("student-modal-gpa"),
    studentModalTier: document.getElementById("student-modal-tier"),
    studentPrimaryInputs: document.getElementById("student-primary-inputs"),
    studentSecondaryBlock: document.getElementById("student-secondary-block"),
    studentSecondaryInputs: document.getElementById("student-secondary-inputs"),
    studentModalError: document.getElementById("student-modal-error"),
    studentModalSubmit: document.getElementById("student-modal-submit"),

    studentBulkForm: document.getElementById("student-bulk-form"),
    studentBulkTextarea: document.getElementById("student-bulk-textarea"),
    bulkAddUnitLabel: document.getElementById("bulk-add-unit-label"),
    studentBulkError: document.getElementById("student-bulk-error"),

    // Bulk Score Modal
    bulkScoreModal: document.getElementById("bulk-score-modal"),
    bulkScoreGroup: document.getElementById("bulk-score-group"),
    bulkScoreSubject: document.getElementById("bulk-score-subject"),
    bulkScoreMode: document.getElementById("bulk-score-mode"),
    bulkScoreTextarea: document.getElementById("bulk-score-textarea"),
    bulkScoreModeHint: document.getElementById("bulk-score-mode-hint"),
    bulkScoreSummary: document.getElementById("bulk-score-summary"),
    bulkScorePreview: document.getElementById("bulk-score-preview"),
    bulkScoreApplyBtn: document.getElementById("bulk-score-apply-btn"),

    // Confirm Modal
    confirmModal: document.getElementById("confirm-modal"),
    confirmModalTitle: document.getElementById("confirm-modal-title"),
    confirmModalMessage: document.getElementById("confirm-modal-message"),
    confirmTypeWrap: document.getElementById("confirm-type-wrap"),
    confirmTypeLabel: document.getElementById("confirm-type-label"),
    confirmTypeInput: document.getElementById("confirm-type-input"),
    confirmModalOk: document.getElementById("confirm-modal-ok"),

    // Import Modal
    importModal: document.getElementById("import-modal"),
    importPreviewSummary: document.getElementById("import-preview-summary"),
    importModalOk: document.getElementById("import-modal-ok"),

    // XLSX Import Modal
    xlsxImportModal: document.getElementById("xlsx-import-modal"),
    importXlsxInput: document.getElementById("import-xlsx-input"),
    xlsxDropzone: document.getElementById("xlsx-dropzone"),
    xlsxPickFileBtn: document.getElementById("xlsx-pick-file-btn"),
    xlsxDownloadTemplateBtn: document.getElementById("xlsx-download-template-btn"),
    xlsxFileBar: document.getElementById("xlsx-file-bar"),
    xlsxFileName: document.getElementById("xlsx-file-name"),
    xlsxFileMeta: document.getElementById("xlsx-file-meta"),
    xlsxReselectBtn: document.getElementById("xlsx-reselect-btn"),
    xlsxParseError: document.getElementById("xlsx-parse-error"),
    xlsxPlanWorkspace: document.getElementById("xlsx-plan-workspace"),
    xlsxModeRadios: Array.from(document.querySelectorAll('input[name="xlsx-mode"]')),
    xlsxPreserveSecWrap: document.getElementById("xlsx-preserve-sec-wrap"),
    xlsxOptPreserveSec: document.getElementById("xlsx-opt-preserve-sec"),
    xlsxOptKeepBlank: document.getElementById("xlsx-opt-keep-blank"),
    xlsxSkippedBox: document.getElementById("xlsx-skipped-box"),
    xlsxSummaryPills: document.getElementById("xlsx-summary-pills"),
    xlsxPlanError: document.getElementById("xlsx-plan-error"),
    xlsxSheetsTableWrap: document.getElementById("xlsx-sheets-table-wrap"),
    xlsxSamplesWrap: document.getElementById("xlsx-samples-wrap"),
    xlsxAlertsWrap: document.getElementById("xlsx-alerts-wrap"),
    xlsxForceErrorsWrap: document.getElementById("xlsx-force-errors-wrap"),
    xlsxForceErrorsCheck: document.getElementById("xlsx-force-errors-check"),
    xlsxApplyBtn: document.getElementById("xlsx-apply-btn"),

    toastContainer: document.getElementById("toast-container"),
  };

  // ==================== HELPERS & TOAST ====================

  function hasOwnUnit(unitKey) {
    return Core.hasOwn(state.data.units, unitKey);
  }

  function getActiveUnit() {
    if (!hasOwnUnit(state.activeUnit)) {
      const keys = Object.keys(state.data.units);
      state.activeUnit = keys[0] || "";
    }
    return hasOwnUnit(state.activeUnit) ? state.data.units[state.activeUnit] : null;
  }

  function isAnyModalOpen() {
    return [el.studentModal, el.bulkScoreModal, el.confirmModal, el.importModal, el.xlsxImportModal].some(
      (m) => m && !m.hidden
    );
  }

  function formatDateTime(iso) {
    if (!iso) return "";
    try {
      const d = new Date(iso);
      return d.toLocaleString("vi-VN", {
        hour: "2-digit",
        minute: "2-digit",
        day: "2-digit",
        month: "2-digit",
        year: "numeric",
      });
    } catch (_) {
      return iso;
    }
  }

  function showToast(message, type, options) {
    const toast = document.createElement("div");
    toast.className = `toast toast-${type || "info"}`;

    const msgSpan = document.createElement("span");
    msgSpan.textContent = message;
    toast.appendChild(msgSpan);

    if (options && options.allowUndo && state.undoStack.length > 0) {
      const undoBtn = document.createElement("button");
      undoBtn.type = "button";
      undoBtn.className = "toast-undo-btn";
      undoBtn.textContent = "Hoàn tác";
      undoBtn.addEventListener("click", () => {
        toast.remove();
        performUndo();
      });
      toast.appendChild(undoBtn);
    }

    el.toastContainer.appendChild(toast);
    const ttl = (options && options.duration) || 3800;
    window.setTimeout(() => {
      toast.remove();
    }, ttl);
  }

  function persistDraft() {
    const currentHash = Core.computeDataHash(state.data);
    state.currentHash = currentHash;
    if (currentHash === state.fileHash) {
      Core.clearDraft();
      state.savedAt = null;
      state.publishedPending = false;
      state.publishedHash = null;
      state.draftSaveFailed = false;
      return;
    }
    const stillPublished = Boolean(state.publishedHash && state.publishedHash === currentHash);
    state.publishedPending = stillPublished;
    const saved = Core.saveDraft(state.data, state.fileHash, {
      publishedHash: stillPublished ? state.publishedHash : null,
      publishedAt: stillPublished ? state.publishedAt : null,
    });
    if (saved.ok && saved.payload) {
      state.savedAt = saved.payload.savedAt;
      state.draftSaveFailed = false;
    } else if (!saved.ok) {
      if (!state.draftSaveFailed) {
        showToast(
          saved.error || "Không thể tự lưu bản nháp cục bộ (hãy xuất file data.js hoặc xuất bản lên GitHub).",
          "warning",
          { duration: 6000 }
        );
      }
      state.draftSaveFailed = true;
    }
  }

  function commitMutation(nextData, toastMessage, options) {
    const opts = options || {};
    if (!opts.skipHistory) {
      state.undoStack.push(Core.cloneData(state.data));
      if (state.undoStack.length > MAX_HISTORY) {
        state.undoStack.shift();
      }
      state.redoStack = [];
    }

    state.data = nextData;
    if (!hasOwnUnit(state.activeUnit)) {
      state.activeUnit = Object.keys(state.data.units)[0] || "";
    }
    persistDraft();

    if (opts.inPlace) {
      renderHeaderStatus();
      renderUnitBar();
      renderDraftInfo();
    } else {
      renderAll();
    }

    if (toastMessage) {
      showToast(toastMessage, opts.toastType || "success", {
        allowUndo: Boolean(opts.allowUndo),
      });
    }
  }

  function performUndo() {
    if (state.undoStack.length === 0) return;
    state.redoStack.push(Core.cloneData(state.data));
    state.data = state.undoStack.pop();
    if (!hasOwnUnit(state.activeUnit)) {
      state.activeUnit = Object.keys(state.data.units)[0] || "";
    }
    persistDraft();
    renderAll();
    showToast("Đã hoàn tác thao tác gần nhất.", "info");
  }

  function performRedo() {
    if (state.redoStack.length === 0) return;
    state.undoStack.push(Core.cloneData(state.data));
    state.data = state.redoStack.pop();
    if (!hasOwnUnit(state.activeUnit)) {
      state.activeUnit = Object.keys(state.data.units)[0] || "";
    }
    persistDraft();
    renderAll();
    showToast("Đã làm lại thao tác.", "info");
  }

  // ==================== MODAL UTILITIES ====================

  function openModal(modalEl) {
    modalEl.hidden = false;
    document.body.style.overflow = "hidden";
  }

  function closeModal(modalEl) {
    modalEl.hidden = true;
    if (!isAnyModalOpen()) {
      document.body.style.overflow = "";
    }
  }

  function openConfirmModal({ title, message, confirmLabel, expectedText, onConfirm }) {
    el.confirmModalTitle.textContent = title || "Xác nhận thao tác";
    el.confirmModalMessage.textContent = message || "";
    el.confirmModalOk.textContent = confirmLabel || "Xác nhận";
    state.confirmAction = { onConfirm, expectedText: expectedText || null };

    if (expectedText) {
      el.confirmTypeWrap.hidden = false;
      el.confirmTypeLabel.innerHTML = `Nhập chính xác <code>${Core.escapeHtml(expectedText)}</code> để xác nhận:`;
      el.confirmTypeInput.value = "";
      el.confirmModalOk.disabled = true;
    } else {
      el.confirmTypeWrap.hidden = true;
      el.confirmTypeInput.value = "";
      el.confirmModalOk.disabled = false;
    }

    openModal(el.confirmModal);
    if (expectedText) {
      el.confirmTypeInput.focus();
    } else {
      el.confirmModalOk.focus();
    }
  }

  // ==================== RENDER FUNCTIONS ====================

  function renderHeaderStatus() {
    el.kicker.textContent = `ĐẠI ĐỘI ${state.data.meta.classUnit} · ${state.data.meta.year.toUpperCase()} · QUẢN TRỊ DỮ LIỆU`;
    document.title = `Quản trị bảng điểm — Đại đội ${state.data.meta.classUnit}`;
    if (el.adminFooterDesc) {
      el.adminFooterDesc.textContent = `Bảng điều khiển quản trị điểm học phần · Đại đội ${state.data.meta.classUnit} · Mọi thay đổi điểm số và hệ số đều tính lại Điểm TB theo chuẩn làm tròn half-up 2 chữ số thập phân.`;
    }
    el.undoBtn.disabled = state.undoStack.length === 0;
    el.redoBtn.disabled = state.redoStack.length === 0;

    const isDirty = state.currentHash !== state.fileHash;

    if (!isDirty) {
      el.syncPill.className = "sync-pill sync-clean";
      el.syncText.textContent = "Đang khớp data.js";
      el.publishTabDot.hidden = true;
    } else if (state.publishedPending) {
      el.syncPill.className = "sync-pill sync-pending";
      el.syncText.textContent = "Đã xuất bản (chờ Pages đồng bộ)";
      el.publishTabDot.hidden = true;
    } else {
      el.syncPill.className = "sync-pill sync-dirty";
      el.syncText.textContent = "Có thay đổi chưa xuất bản";
      el.publishTabDot.hidden = false;
    }

    el.staleBanner.hidden = !state.staleDraft;
  }

  function renderUnitBar() {
    const unitKeys = Object.keys(state.data.units);
    el.unitTabs.innerHTML = unitKeys
      .map((uKey) => {
        const u = state.data.units[uKey];
        const active = uKey === state.activeUnit;
        return `
          <button type="button" class="unit-tab ${active ? "is-active" : ""}" role="tab" aria-selected="${active}" data-unit-key="${Core.escapeHtml(uKey)}" title="${Core.escapeHtml(u.title)}">
            <span class="unit-tab-code">${Core.escapeHtml(u.label)}</span>
            <span class="unit-tab-count">${u.students.length}</span>
          </button>
        `;
      })
      .join("");

    const unit = getActiveUnit();
    if (!unit) {
      el.unitKpiGrid.innerHTML = "";
      return;
    }
    const stats = Core.computeUnitStats(unit);
    const totalAllStudents = state.data.meta.totalStudents;
    const avgTier = Core.getTier(stats.avgGpa);
    const unitHeading = unit.title && unit.title.toLowerCase().includes(unit.label.toLowerCase())
      ? unit.title
      : unit.title
      ? `${unit.title} (${unit.label})`
      : `Đơn vị ${unit.label}`;

    el.unitKpiGrid.innerHTML = `
      <div class="admin-kpi">
        <div class="admin-kpi-label">Quân số ${Core.escapeHtml(unitHeading)}</div>
        <div class="admin-kpi-value">${stats.studentCount} học viên</div>
        <div class="admin-kpi-sub">Toàn đại đội ${Core.escapeHtml(state.data.meta.classUnit)}: <strong>${totalAllStudents}</strong> học viên</div>
      </div>
      <div class="admin-kpi">
        <div class="admin-kpi-label">Học phần &amp; Tổng hệ số</div>
        <div class="admin-kpi-value">${stats.primaryCount} môn · ${Core.formatCredit(stats.totalCredits)} HS</div>
        <div class="admin-kpi-sub">Tham khảo (C–H): ${stats.secondaryCount} môn${stats.missingWeightedCells > 0 ? ` · Thiếu ${stats.missingWeightedCells} ô điểm` : " · Đủ điểm có hệ số"}</div>
      </div>
      <div class="admin-kpi">
        <div class="admin-kpi-label">Điểm TB trung bình đơn vị</div>
        <div class="admin-kpi-value">${Core.formatGpa(stats.avgGpa)}</div>
        <div class="admin-kpi-sub"><span class="mini-pill tier-${avgTier.key}">Mức chung: ${Core.escapeHtml(avgTier.label)}</span></div>
      </div>
      <div class="admin-kpi">
        <div class="admin-kpi-label">Phân bố xếp loại (${Core.escapeHtml(unit.label)})</div>
        <div class="admin-kpi-value" style="font-size:0.9rem;display:flex;flex-wrap:wrap;gap:5px;margin-top:4px;">
          <span class="mini-pill tier-excellent">Giỏi: ${stats.tiers.excellent}</span>
          <span class="mini-pill tier-good">Khá: ${stats.tiers.good}</span>
          <span class="mini-pill tier-pass">Đạt: ${stats.tiers.pass}</span>
          <span class="mini-pill tier-fail">KĐ: ${stats.tiers.fail}</span>
        </div>
        <div class="admin-kpi-sub">${stats.tiers.neutral > 0 ? `Chưa có ĐTB: ${stats.tiers.neutral}` : "100% học viên đã có Điểm TB"}</div>
      </div>
    `;
  }

  function getFilteredStudents(unit) {
    const qNorm = Core.normalizeText(state.filterQuery);
    const tokens = qNorm ? qNorm.split(" ").filter(Boolean) : [];
    const isPrimary = state.gradeGroup === "primary";
    const subjCount = isPrimary ? unit.primarySubjects.length : unit.secondarySubjects.length;

    const list = [];
    unit.students.forEach((student, originalIndex) => {
      if (qNorm) {
        const variants = [student.name].concat(Array.isArray(student.aliases) ? student.aliases : []);
        const matched = variants.some((v) => {
          const vn = Core.normalizeText(v);
          return vn.includes(qNorm) || tokens.every((t) => vn.includes(t));
        });
        if (!matched) return;
      }

      if (state.filterTier !== "all") {
        if (state.filterTier === "missing") {
          const arr = isPrimary ? student.primary : student.secondary;
          let hasMissing = false;
          for (let i = 0; i < subjCount; i += 1) {
            if (arr[i] === null || arr[i] === undefined) {
              hasMissing = true;
              break;
            }
          }
          if (!hasMissing) return;
        } else {
          const tier = Core.getTier(student.gpa);
          if (tier.key !== state.filterTier) return;
        }
      }

      list.push({ student, originalIndex });
    });
    return list;
  }

  function renderGradeMatrix() {
    const unit = getActiveUnit();
    if (!unit) {
      el.gradeMatrixWrap.innerHTML = `<div class="empty-state"><h3>Chưa có đơn vị nào</h3></div>`;
      el.filterCountLabel.textContent = "";
      return;
    }

    const isPrimary = state.gradeGroup === "primary";
    el.groupPrimaryBtn.classList.toggle("is-active", isPrimary);
    el.groupSecondaryBtn.classList.toggle("is-active", !isPrimary);

    const subjects = isPrimary ? unit.primarySubjects : unit.secondarySubjects;
    const filtered = getFilteredStudents(unit);

    el.filterCountLabel.textContent =
      filtered.length === unit.students.length
        ? `Hiển thị ${unit.students.length} học viên`
        : `Hiển thị ${filtered.length} / ${unit.students.length} học viên`;

    if (unit.students.length === 0) {
      el.gradeMatrixWrap.innerHTML = `
        <div class="empty-state">
          <h3>Đơn vị ${Core.escapeHtml(unit.label)} chưa có học viên</h3>
          <p>Nhấn <strong>+ Thêm học viên</strong> ở góc trên để thêm từng học viên hoặc dán danh sách nhiều học viên cùng lúc.</p>
        </div>
      `;
      return;
    }

    if (filtered.length === 0) {
      el.gradeMatrixWrap.innerHTML = `
        <div class="empty-state">
          <h3>Không có học viên nào khớp bộ lọc</h3>
          <p>Hãy xóa từ khóa tìm kiếm hoặc đổi bộ lọc xếp loại.</p>
        </div>
      `;
      return;
    }

    const noSubjectsBanner =
      subjects.length === 0
        ? `
          <div class="matrix-inline-banner">
            <span>Đơn vị <strong>${Core.escapeHtml(unit.label)}</strong> chưa có học phần nào trong nhóm <strong>${isPrimary ? "Chính (R–Y)" : "Tham khảo (C–H)"}</strong>. Bạn vẫn có thể xem/sửa/xóa danh sách học viên bên dưới.</span>
            <button type="button" class="btn btn-primary btn-xs" data-goto-subject="${isPrimary ? "primary" : "secondary"}">+ Thêm học phần</button>
          </div>
        `
        : "";

    const subjectHeadersHtml = subjects
      .map((subj, idx) => {
        if (isPrimary) {
          const hasCredit = subj.credit !== null && subj.credit !== undefined;
          const creditText = hasCredit ? `HS: ${Core.formatCredit(subj.credit)}` : "Chưa gắn";
          return `
            <th class="th-subj">
              <div class="th-subj-wrap">
                <span class="th-subj-code">${Core.escapeHtml(subj.code)}</span>
                <button type="button" class="th-subj-credit ${hasCredit ? "" : "is-unweighted"}" data-goto-subject="primary" title="Nhấn để sửa mã học phần hoặc hệ số">${Core.escapeHtml(creditText)}</button>
              </div>
            </th>
          `;
        }
        return `
          <th class="th-subj">
            <div class="th-subj-wrap">
              <span class="th-subj-code">${Core.escapeHtml(subj)}</span>
              <span class="th-subj-credit is-unweighted" style="cursor:default;">C–H</span>
            </div>
          </th>
        `;
      })
      .join("");

    const rowsHtml = filtered
      .map(({ student, originalIndex }, rowPos) => {
        const scores = isPrimary ? student.primary : student.secondary;
        const gpaTier = Core.getTier(student.gpa);
        const aliasHtml =
          Array.isArray(student.aliases) && student.aliases.length > 0
            ? `<span class="student-alias-note" title="Tên gọi khác: ${Core.escapeHtml(student.aliases.join(", "))}">Alias: ${Core.escapeHtml(student.aliases.join(", "))}</span>`
            : "";

        const scoreCellsHtml = subjects
          .map((subj, sIdx) => {
            const val = scores[sIdx];
            const formatted = val === null || val === undefined ? "" : Core.formatScore(val);
            const subjCode = isPrimary ? subj.code : subj;
            const classes = ["score-cell-input"];
            if (formatted === "") {
              classes.push("is-empty");
            } else if (Number(val) < 5.0) {
              classes.push("is-fail");
            }
            return `
              <td class="score-cell">
                <input
                  type="text"
                  inputmode="decimal"
                  class="${classes.join(" ")}"
                  value="${Core.escapeHtml(formatted)}"
                  placeholder="—"
                  aria-label="Điểm môn ${Core.escapeHtml(subjCode)} của ${Core.escapeHtml(student.name)}"
                  data-row-pos="${rowPos}"
                  data-student-index="${originalIndex}"
                  data-subject-index="${sIdx}"
                  data-group="${isPrimary ? "primary" : "secondary"}"
                />
              </td>
            `;
          })
          .join("");

        return `
          <tr data-student-row="${originalIndex}">
            <td class="sticky-col-stt">${originalIndex + 1}</td>
            <td class="sticky-col-name">
              <div class="student-name-cell">
                <span class="student-name-text" title="${Core.escapeHtml(student.name)}">${Core.escapeHtml(student.name)}</span>
                ${aliasHtml}
              </div>
            </td>
            ${scoreCellsHtml}
            <td class="col-gpa" data-gpa-cell="${originalIndex}">${Core.formatGpa(student.gpa)}</td>
            <td class="col-tier" data-tier-cell="${originalIndex}">
              <span class="status-tag tier-${gpaTier.key}">${Core.escapeHtml(gpaTier.label)}</span>
            </td>
            <td class="col-actions">
              <div class="row-actions">
                <button type="button" class="btn-icon" data-edit-student="${originalIndex}" title="Sửa thông tin &amp; bảng điểm học viên" aria-label="Sửa ${Core.escapeHtml(student.name)}">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" />
                    <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z" />
                  </svg>
                </button>
                <button type="button" class="btn-icon btn-icon-danger" data-delete-student="${originalIndex}" title="Xóa học viên khỏi đơn vị" aria-label="Xóa ${Core.escapeHtml(student.name)}">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <polyline points="3 6 5 6 21 6" />
                    <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6" />
                    <path d="M10 11v6" />
                    <path d="M14 11v6" />
                  </svg>
                </button>
              </div>
            </td>
          </tr>
        `;
      })
      .join("");

    el.gradeMatrixWrap.innerHTML = `
      ${noSubjectsBanner}
      <table class="matrix-table">
        <thead>
          <tr>
            <th class="sticky-col-stt">STT</th>
            <th class="sticky-col-name">Họ và tên</th>
            ${subjectHeadersHtml}
            <th class="col-gpa">Điểm TB</th>
            <th class="col-tier">Xếp loại</th>
            <th class="col-actions">Thao tác</th>
          </tr>
        </thead>
        <tbody>
          ${rowsHtml}
        </tbody>
      </table>
    `;
  }

  function renderSubjectsPanel() {
    const unit = getActiveUnit();
    if (!unit) return;

    el.subjPrimaryUnitLabel.textContent = unit.label;
    el.subjSecondaryUnitLabel.textContent = unit.label;
    el.subjPrimaryCreditPill.textContent = `Tổng hệ số: ${Core.formatCredit(unit.totalCredits)} (${unit.primarySubjects.length} môn)`;
    el.subjSecondaryCountPill.textContent = `${unit.secondarySubjects.length} môn`;

    // Primary Subjects Table
    if (unit.primarySubjects.length === 0) {
      el.primarySubjectsList.innerHTML = `<div class="empty-state"><p>Đơn vị ${Core.escapeHtml(unit.label)} chưa có học phần chính nào.</p></div>`;
    } else {
      const totalSt = unit.students.length;
      const rows = unit.primarySubjects
        .map((subj, idx) => {
          const scored = unit.students.filter((st) => st.primary[idx] !== null && st.primary[idx] !== undefined).length;
          return `
            <tr data-primary-subj-row="${idx}">
              <td>
                <div class="order-btns">
                  <button type="button" class="btn-icon" data-move-subj="primary" data-from="${idx}" data-to="${idx - 1}" ${idx === 0 ? "disabled" : ""} title="Đưa lên">↑</button>
                  <button type="button" class="btn-icon" data-move-subj="primary" data-from="${idx}" data-to="${idx + 1}" ${idx === unit.primarySubjects.length - 1 ? "disabled" : ""} title="Đưa xuống">↓</button>
                </div>
              </td>
              <td>
                <input type="text" class="text-input mono-input subject-inline-input subject-code-input" data-field="code" value="${Core.escapeHtml(subj.code)}" maxlength="30" aria-label="Mã học phần #${idx + 1}" />
              </td>
              <td>
                <input type="text" inputmode="decimal" class="text-input mono-input subject-inline-input subject-credit-input" data-field="credit" value="${Core.escapeHtml(Core.formatCredit(subj.credit))}" placeholder="Chưa gắn" aria-label="Hệ số môn ${Core.escapeHtml(subj.code)}" />
              </td>
              <td><span class="subject-progress">${scored}/${totalSt}</span></td>
              <td>
                <div class="row-actions">
                  <button type="button" class="btn btn-primary btn-xs" data-save-primary="${idx}">Lưu</button>
                  <button type="button" class="btn btn-secondary btn-xs" data-quick-paste="primary" data-subj-index="${idx}" title="Dán điểm hàng loạt cho môn này">Nhập điểm</button>
                  <button type="button" class="btn-icon btn-icon-danger" data-delete-primary="${idx}" title="Xóa học phần ${Core.escapeHtml(subj.code)}" aria-label="Xóa học phần ${Core.escapeHtml(subj.code)}">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                      <polyline points="3 6 5 6 21 6" />
                      <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6" />
                    </svg>
                  </button>
                </div>
              </td>
            </tr>
          `;
        })
        .join("");

      el.primarySubjectsList.innerHTML = `
        <div class="subject-dirty-bar" data-dirty-bar="primary" hidden>
          <span data-dirty-text="primary">Có thay đổi chưa lưu.</span>
          <button type="button" class="btn btn-primary btn-xs" data-save-all-primary>Lưu tất cả thay đổi</button>
        </div>
        <table class="subject-table">
          <thead>
            <tr>
              <th>Thứ tự</th>
              <th>Mã HP</th>
              <th>Hệ số</th>
              <th>Đã có điểm</th>
              <th>Thao tác</th>
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
      `;
    }

    // Secondary Subjects Table
    if (unit.secondarySubjects.length === 0) {
      el.secondarySubjectsList.innerHTML = `<div class="empty-state"><p>Đơn vị ${Core.escapeHtml(unit.label)} chưa có môn tham khảo (C–H) nào.</p></div>`;
    } else {
      const totalSt = unit.students.length;
      const rows = unit.secondarySubjects
        .map((code, idx) => {
          const scored = unit.students.filter((st) => st.secondary[idx] !== null && st.secondary[idx] !== undefined).length;
          return `
            <tr data-secondary-subj-row="${idx}">
              <td>
                <div class="order-btns">
                  <button type="button" class="btn-icon" data-move-subj="secondary" data-from="${idx}" data-to="${idx - 1}" ${idx === 0 ? "disabled" : ""} title="Đưa lên">↑</button>
                  <button type="button" class="btn-icon" data-move-subj="secondary" data-from="${idx}" data-to="${idx + 1}" ${idx === unit.secondarySubjects.length - 1 ? "disabled" : ""} title="Đưa xuống">↓</button>
                </div>
              </td>
              <td>
                <input type="text" class="text-input mono-input subject-inline-input subject-code-input" data-field="code" value="${Core.escapeHtml(code)}" maxlength="30" aria-label="Mã môn tham khảo #${idx + 1}" />
              </td>
              <td><span class="subject-progress">${scored}/${totalSt}</span></td>
              <td>
                <div class="row-actions">
                  <button type="button" class="btn btn-primary btn-xs" data-save-secondary="${idx}">Lưu</button>
                  <button type="button" class="btn btn-secondary btn-xs" data-quick-paste="secondary" data-subj-index="${idx}">Nhập điểm</button>
                  <button type="button" class="btn-icon btn-icon-danger" data-delete-secondary="${idx}" title="Xóa môn ${Core.escapeHtml(code)}" aria-label="Xóa môn ${Core.escapeHtml(code)}">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                      <polyline points="3 6 5 6 21 6" />
                      <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6" />
                    </svg>
                  </button>
                </div>
              </td>
            </tr>
          `;
        })
        .join("");

      el.secondarySubjectsList.innerHTML = `
        <div class="subject-dirty-bar" data-dirty-bar="secondary" hidden>
          <span data-dirty-text="secondary">Có thay đổi chưa lưu.</span>
          <button type="button" class="btn btn-primary btn-xs" data-save-all-secondary>Lưu tất cả thay đổi</button>
        </div>
        <table class="subject-table">
          <thead>
            <tr>
              <th>Thứ tự</th>
              <th>Mã môn</th>
              <th>Đã có điểm</th>
              <th>Thao tác</th>
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
      `;
    }
  }

  function renderUnitsPanel() {
    el.metaClassUnit.value = state.data.meta.classUnit;
    el.metaYear.value = state.data.meta.year;

    const unitKeys = Object.keys(state.data.units);
    el.newUnitCopyFrom.innerHTML =
      `<option value="">Không sao chép (danh sách học phần trống)</option>` +
      unitKeys
        .map((k) => {
          const u = state.data.units[k];
          return `<option value="${Core.escapeHtml(k)}" ${k === state.activeUnit ? "selected" : ""}>Sao chép từ ${Core.escapeHtml(u.label)} (${u.primarySubjects.length} môn chính, ${u.secondarySubjects.length} môn C–H)</option>`;
        })
        .join("");

    el.unitsManagementList.innerHTML = unitKeys
      .map((uKey) => {
        const u = state.data.units[uKey];
        const stats = Core.computeUnitStats(u);
        const disableDelete = unitKeys.length <= 1;
        return `
          <div class="unit-manage-item" data-unit-manage="${Core.escapeHtml(uKey)}">
            <div class="unit-manage-top">
              <div class="unit-manage-meta">
                <span class="subject-code">${Core.escapeHtml(u.label)}</span>
                <span class="section-pill">${stats.studentCount} học viên</span>
                <span class="section-pill">${stats.primaryCount} môn chính · ${Core.formatCredit(stats.totalCredits)} HS</span>
                <span class="section-pill">ĐTB chung: ${Core.formatGpa(stats.avgGpa)}</span>
              </div>
              <button type="button" class="btn btn-ghost btn-xs" data-open-unit="${Core.escapeHtml(uKey)}">Mở bảng điểm →</button>
            </div>
            <div class="unit-manage-row">
              <input type="text" class="text-input" data-unit-title-input value="${Core.escapeHtml(u.title)}" aria-label="Tên hiển thị đơn vị ${Core.escapeHtml(u.label)}" />
              <button type="button" class="btn btn-primary btn-xs" data-save-unit-title="${Core.escapeHtml(uKey)}">Lưu tên</button>
              <button type="button" class="btn btn-danger-outline btn-xs" data-delete-unit="${Core.escapeHtml(uKey)}" ${disableDelete ? "disabled" : ""}>Xóa đơn vị</button>
            </div>
          </div>
        `;
      })
      .join("");
  }

  function renderDraftInfo() {
    const isDirty = state.currentHash !== state.fileHash;
    if (!isDirty) {
      el.draftInfoText.textContent = "Dữ liệu hiện tại đang khớp 100% với file data.js gốc. Không có bản nháp cục bộ nào.";
      el.resetDraftBtn.disabled = true;
    } else if (state.publishedPending) {
      el.draftInfoText.textContent = `Đã đồng bộ với GitHub lúc ${formatDateTime(state.publishedAt)}. Bản nháp cục bộ sẽ tự động dọn khi GitHub Pages cập nhật xong data.js (~1–2 phút).`;
      el.resetDraftBtn.disabled = false;
    } else {
      el.draftInfoText.textContent = `Đang có thay đổi cục bộ (lưu tạm lúc ${formatDateTime(state.savedAt) || "vừa xong"}). Học viên ở máy khác sẽ chưa thấy cho đến khi bạn xuất bản lên GitHub hoặc thay thế file data.js.`;
      el.resetDraftBtn.disabled = false;
    }
  }

  function renderAll() {
    renderHeaderStatus();
    renderUnitBar();
    renderGradeMatrix();
    renderSubjectsPanel();
    renderUnitsPanel();
    renderDraftInfo();
  }

  function switchTab(tabKey) {
    state.activeTab = tabKey;
    el.workspaceTabs.forEach((btn) => {
      const active = btn.getAttribute("data-tab") === tabKey;
      btn.classList.toggle("is-active", active);
      btn.setAttribute("aria-selected", String(active));
    });
    Object.keys(el.panels).forEach((k) => {
      el.panels[k].hidden = k !== tabKey;
    });
    if (tabKey === "grades") {
      renderGradeMatrix();
    } else if (tabKey === "subjects") {
      renderSubjectsPanel();
    } else if (tabKey === "units") {
      renderUnitsPanel();
    } else if (tabKey === "publish") {
      renderDraftInfo();
      if (!el.ghCommitMsg.value.trim()) {
        const now = new Date();
        const pad = (n) => String(n).padStart(2, "0");
        const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
        el.ghCommitMsg.value = `Cập nhật bảng điểm ${state.data.meta.classUnit} (${stamp})`;
      }
    }
  }

  // ==================== INLINE MATRIX SCORE EDITING ====================

  function commitScoreCell(input) {
    const studentIndex = Number(input.getAttribute("data-student-index"));
    const subjectIndex = Number(input.getAttribute("data-subject-index"));
    const group = input.getAttribute("data-group");
    const unit = getActiveUnit();
    if (!unit || !unit.students[studentIndex]) return false;

    const scoresArr = group === "primary" ? unit.students[studentIndex].primary : unit.students[studentIndex].secondary;
    const prevVal = scoresArr[subjectIndex];

    const parsed = Core.parseScore(input.value);
    if (!parsed.ok) {
      input.classList.add("is-invalid");
      input.title = parsed.error;
      if (input.dataset.lastInvalidValue !== input.value) {
        input.dataset.lastInvalidValue = input.value;
        showToast(parsed.error, "error");
      }
      return false;
    }

    input.classList.remove("is-invalid");
    input.removeAttribute("title");
    delete input.dataset.lastInvalidValue;
    const formatted = parsed.value === null ? "" : Core.formatScore(parsed.value);
    input.value = formatted;
    input.classList.toggle("is-empty", formatted === "");
    input.classList.toggle("is-fail", parsed.value !== null && parsed.value < 5.0);

    if (parsed.value === prevVal) {
      return true;
    }

    const res = Core.setStudentScore(state.data, state.activeUnit, studentIndex, group, subjectIndex, parsed.value);
    if (!res.ok) {
      input.classList.add("is-invalid");
      showToast(res.error, "error");
      return false;
    }

    commitMutation(res.data, null, { inPlace: true });

    // Cập nhật ngay ô Điểm TB và Xếp loại của hàng đó mà không mất focus ô nhập
    const gpaCell = el.gradeMatrixWrap.querySelector(`[data-gpa-cell="${studentIndex}"]`);
    const tierCell = el.gradeMatrixWrap.querySelector(`[data-tier-cell="${studentIndex}"]`);
    if (gpaCell && tierCell) {
      const updatedStudent = state.data.units[state.activeUnit].students[studentIndex];
      const tier = Core.getTier(updatedStudent.gpa);
      gpaCell.textContent = Core.formatGpa(updatedStudent.gpa);
      tierCell.innerHTML = `<span class="status-tag tier-${tier.key}">${Core.escapeHtml(tier.label)}</span>`;
    }

    input.classList.remove("is-saved-flash");
    void input.offsetWidth;
    input.classList.add("is-saved-flash");
    return true;
  }

  function focusMatrixCell(rowPos, subjectIndex) {
    const target = el.gradeMatrixWrap.querySelector(
      `input.score-cell-input[data-row-pos="${rowPos}"][data-subject-index="${subjectIndex}"]`
    );
    if (target) {
      target.focus();
      target.select();
    }
  }

  // ==================== STUDENT MODAL (ADD / EDIT / BULK ADD) ====================

  function updateModalGpaPreview() {
    const unitKey = state.editingStudent ? state.editingStudent.unitKey : state.activeUnit;
    const unit = hasOwnUnit(unitKey) ? state.data.units[unitKey] : getActiveUnit();
    if (!unit) return;
    const inputs = Array.from(el.studentPrimaryInputs.querySelectorAll("input[data-primary-idx]"));
    const scores = inputs.map((inp) => {
      const p = Core.parseScore(inp.value);
      inp.classList.toggle("is-invalid", !p.ok);
      return p.ok ? p.value : null;
    });

    const isEdit = state.editingStudent && state.editingStudent.mode === "edit";
    const targetUnitKey =
      isEdit && !el.studentTransferRow.hidden && hasOwnUnit(el.studentModalUnit.value)
        ? el.studentModalUnit.value
        : unitKey;

    let gpa = null;
    if (isEdit && targetUnitKey !== unitKey) {
      const targetUnit = state.data.units[targetUnitKey];
      const primaryMap = new Map();
      const droppedCodes = [];
      const targetPrimarySet = new Set(targetUnit.primarySubjects.map((s) => s.code.trim().toLowerCase()));
      unit.primarySubjects.forEach((subj, idx) => {
        const key = subj.code.trim().toLowerCase();
        primaryMap.set(key, scores[idx]);
        if (scores[idx] !== null && scores[idx] !== undefined && !targetPrimarySet.has(key)) {
          droppedCodes.push(subj.code);
        }
      });
      const mappedPrimary = targetUnit.primarySubjects.map((s) => {
        const k = s.code.trim().toLowerCase();
        return primaryMap.has(k) ? primaryMap.get(k) : null;
      });
      gpa = Core.calculateStudentGpa(targetUnit.primarySubjects, mappedPrimary);

      if (el.studentTransferWarning) {
        if (droppedCodes.length > 0) {
          el.studentTransferWarning.textContent = `Cảnh báo: Đơn vị đích ${targetUnit.label} chưa có các học phần (${droppedCodes.join(", ")}), nên điểm các môn này sẽ không được chuyển theo.`;
          el.studentTransferWarning.hidden = false;
        } else {
          el.studentTransferWarning.textContent = `Điểm TB dự kiến đang được tính theo hệ số học phần của đơn vị đích ${targetUnit.label}.`;
          el.studentTransferWarning.hidden = false;
        }
      }
    } else {
      gpa = Core.calculateStudentGpa(unit.primarySubjects, scores);
      if (el.studentTransferWarning) {
        el.studentTransferWarning.hidden = true;
      }
    }

    const tier = Core.getTier(gpa);
    el.studentModalGpa.textContent = Core.formatGpa(gpa);
    el.studentModalTier.className = `status-tag tier-${tier.key}`;
    el.studentModalTier.textContent = tier.label;
  }

  function checkDuplicateStudentName() {
    const unit = getActiveUnit();
    if (!unit) return;
    const qNorm = Core.normalizeText(el.studentModalName.value);
    if (!qNorm) {
      el.studentDupWarning.hidden = true;
      return;
    }
    const excludeIdx =
      state.editingStudent && state.editingStudent.mode === "edit" ? state.editingStudent.studentIndex : -1;
    const dup = unit.students.find(
      (st, idx) => idx !== excludeIdx && Core.normalizeText(st.name) === qNorm
    );
    if (dup) {
      el.studentDupWarning.textContent = `Lưu ý: Đã có học viên "${dup.name}" trong đơn vị ${unit.label}. Vẫn có thể lưu nếu 2 học viên trùng tên.`;
      el.studentDupWarning.hidden = false;
    } else {
      el.studentDupWarning.hidden = true;
    }
  }

  function setStudentAddMode(mode) {
    state.studentAddMode = mode;
    el.modeSingleBtn.classList.toggle("is-active", mode === "single");
    el.modeBulkBtn.classList.toggle("is-active", mode === "bulk");
    el.studentSingleForm.hidden = mode !== "single";
    el.studentBulkForm.hidden = mode !== "bulk";
    if (mode === "bulk") {
      el.studentBulkTextarea.focus();
    } else {
      el.studentModalName.focus();
    }
  }

  function openStudentModal(mode, studentIndex) {
    const unit = getActiveUnit();
    if (!unit) return;

    state.editingStudent = { mode, unitKey: state.activeUnit, studentIndex: mode === "edit" ? studentIndex : -1 };
    const student = mode === "edit" ? unit.students[studentIndex] : null;

    el.studentModalTitle.textContent =
      mode === "edit" ? `Chỉnh sửa học viên — ${unit.label}` : `Thêm học viên vào đơn vị ${unit.label}`;
    el.studentModalSubmit.textContent = mode === "edit" ? "Lưu thay đổi" : "Thêm học viên";
    el.studentAddModeBar.hidden = mode === "edit";
    el.studentModalError.hidden = true;
    el.studentBulkError.hidden = true;
    el.studentDupWarning.hidden = true;
    el.bulkAddUnitLabel.textContent = unit.label;
    el.studentBulkTextarea.value = "";

    el.studentModalName.value = student ? student.name : "";
    el.studentModalAliases.value =
      student && Array.isArray(student.aliases) ? student.aliases.join(", ") : "";

    const unitKeys = Object.keys(state.data.units);
    if (mode === "edit" && unitKeys.length > 1) {
      el.studentTransferRow.hidden = false;
      el.studentModalUnit.innerHTML = unitKeys
        .map((k) => {
          const u = state.data.units[k];
          return `<option value="${Core.escapeHtml(k)}" ${k === state.activeUnit ? "selected" : ""}>${Core.escapeHtml(u.label)} — ${Core.escapeHtml(u.title)}</option>`;
        })
        .join("");
    } else {
      el.studentTransferRow.hidden = true;
    }

    if (unit.primarySubjects.length === 0) {
      el.studentPrimaryInputs.innerHTML = `<p class="field-hint">Chưa có học phần chính nào.</p>`;
    } else {
      el.studentPrimaryInputs.innerHTML = unit.primarySubjects
        .map((subj, idx) => {
          const val = student ? student.primary[idx] : null;
          const fmt = val === null || val === undefined ? "" : Core.formatScore(val);
          const creditStr = subj.credit !== null ? `HS: ${Core.formatCredit(subj.credit)}` : "Chưa gắn";
          return `
            <div class="score-input-card">
              <div class="score-input-card-head">
                <span class="score-input-card-code">${Core.escapeHtml(subj.code)}</span>
                <span class="score-input-card-credit">${Core.escapeHtml(creditStr)}</span>
              </div>
              <input type="text" inputmode="decimal" class="text-input mono-input" data-primary-idx="${idx}" value="${Core.escapeHtml(fmt)}" placeholder="—" />
            </div>
          `;
        })
        .join("");
    }

    if (unit.secondarySubjects.length === 0) {
      el.studentSecondaryBlock.hidden = true;
      el.studentSecondaryInputs.innerHTML = "";
    } else {
      el.studentSecondaryBlock.hidden = false;
      el.studentSecondaryInputs.innerHTML = unit.secondarySubjects
        .map((code, idx) => {
          const val = student ? student.secondary[idx] : null;
          const fmt = val === null || val === undefined ? "" : Core.formatScore(val);
          return `
            <div class="score-input-card">
              <div class="score-input-card-head">
                <span class="score-input-card-code">${Core.escapeHtml(code)}</span>
                <span class="score-input-card-credit">C–H</span>
              </div>
              <input type="text" inputmode="decimal" class="text-input mono-input" data-secondary-idx="${idx}" value="${Core.escapeHtml(fmt)}" placeholder="—" />
            </div>
          `;
        })
        .join("");
    }

    setStudentAddMode("single");
    updateModalGpaPreview();
    openModal(el.studentModal);
    el.studentModalName.focus();
  }

  // ==================== BULK SCORE MODAL ====================

  function populateBulkSubjectOptions(group, preselectIdx) {
    const unit = getActiveUnit();
    if (!unit) return;
    const isPrimary = group === "primary";
    const subjects = isPrimary ? unit.primarySubjects : unit.secondarySubjects;
    if (subjects.length === 0) {
      el.bulkScoreSubject.innerHTML = `<option value="">(Chưa có học phần)</option>`;
      return;
    }
    el.bulkScoreSubject.innerHTML = subjects
      .map((s, idx) => {
        const label = isPrimary
          ? `${s.code} (${s.credit !== null ? `HS: ${Core.formatCredit(s.credit)}` : "Chưa gắn HS"})`
          : `${s} (C–H)`;
        const selected = idx === preselectIdx ? "selected" : "";
        return `<option value="${idx}" ${selected}>${Core.escapeHtml(label)}</option>`;
      })
      .join("");
  }

  function updateBulkScoreHint() {
    if (el.bulkScoreMode.value === "order") {
      el.bulkScoreTextarea.placeholder = "VD (mỗi dòng 1 điểm theo STT):\n7.9\n8,2\n-\n7.5";
      el.bulkScoreModeHint.innerHTML =
        "Mỗi dòng tương ứng 1 học viên theo đúng thứ tự danh sách hiện tại của đơn vị. Nhập <code>-</code> hoặc để trống để đặt chưa có điểm.";
    } else {
      el.bulkScoreTextarea.placeholder = "VD (copy 2 cột Họ tên & Điểm từ Excel):\nPhan Nhật Hoàng\t8.5\nVương Văn Hiệp\t7,8";
      el.bulkScoreModeHint.innerHTML =
        "Mỗi dòng gồm <strong>Họ và tên</strong> và <strong>Điểm</strong> (cách nhau bằng Tab, dấu chấm phẩy <code>;</code> hoặc khoảng trắng cuối dòng). Hỗ trợ có dấu / không dấu.";
    }
  }

  function refreshBulkPreview() {
    const unit = getActiveUnit();
    if (!unit) return;
    const group = el.bulkScoreGroup.value;
    const rawSubjVal = el.bulkScoreSubject.value;
    const subjIdx = rawSubjVal === "" ? -1 : Number(rawSubjVal);
    const subjects = group === "primary" ? unit.primarySubjects : unit.secondarySubjects;

    if (subjects.length === 0) {
      state.bulkPreview = null;
      el.bulkScoreSummary.innerHTML = `<span class="status-tag tier-pass">Đơn vị ${Core.escapeHtml(unit.label)} chưa có học phần nào trong nhóm này. Hãy thêm học phần trước.</span>`;
      el.bulkScoreSummary.hidden = false;
      el.bulkScorePreview.hidden = true;
      el.bulkScoreApplyBtn.disabled = true;
      return;
    }

    if (unit.students.length === 0) {
      state.bulkPreview = null;
      el.bulkScoreSummary.innerHTML = `<span class="status-tag tier-pass">Đơn vị ${Core.escapeHtml(unit.label)} chưa có học viên nào để nhập điểm.</span>`;
      el.bulkScoreSummary.hidden = false;
      el.bulkScorePreview.hidden = true;
      el.bulkScoreApplyBtn.disabled = true;
      return;
    }

    if (!el.bulkScoreTextarea.value.trim() || subjIdx < 0 || Number.isNaN(subjIdx) || !subjects[subjIdx]) {
      state.bulkPreview = null;
      el.bulkScoreSummary.hidden = true;
      el.bulkScorePreview.hidden = true;
      el.bulkScoreApplyBtn.disabled = true;
      return;
    }

    const preview = Core.parseBulkScores(unit, group, subjIdx, el.bulkScoreTextarea.value, el.bulkScoreMode.value);
    state.bulkPreview = preview;

    const pills = [
      `<span class="status-tag tier-excellent">Hợp lệ: ${preview.validCount}</span>`,
    ];
    if (preview.errorCount > 0) {
      pills.push(`<span class="status-tag tier-fail">Lỗi: ${preview.errorCount}</span>`);
    }
    preview.warnings.forEach((w) => {
      pills.push(`<span class="status-tag tier-pass">${Core.escapeHtml(w)}</span>`);
    });
    el.bulkScoreSummary.innerHTML = pills.join("");
    el.bulkScoreSummary.hidden = false;

    if (preview.rows.length === 0) {
      el.bulkScorePreview.hidden = true;
      el.bulkScoreApplyBtn.disabled = true;
      return;
    }

    const rowsHtml = preview.rows
      .map((r) => {
        const oldStr = r.oldScore === null || r.oldScore === undefined ? "—" : Core.formatScore(r.oldScore);
        const newStr = r.status === "ok" ? (r.newScore === null ? "—" : Core.formatScore(r.newScore)) : "Lỗi";
        return `
          <tr class="${r.status === "error" ? "bulk-row-error" : ""}">
            <td class="mono-input">${r.lineNo}</td>
            <td>${Core.escapeHtml(r.studentName)}</td>
            <td class="mono-input">${Core.escapeHtml(oldStr)}</td>
            <td class="mono-input"><strong>${Core.escapeHtml(newStr)}</strong></td>
            <td>${Core.escapeHtml(r.message)}</td>
          </tr>
        `;
      })
      .join("");

    el.bulkScorePreview.innerHTML = `
      <table class="bulk-table">
        <thead>
          <tr>
            <th>Dòng</th>
            <th>Học viên</th>
            <th>Điểm cũ</th>
            <th>Điểm mới</th>
            <th>Trạng thái</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;
    el.bulkScorePreview.hidden = false;
    el.bulkScoreApplyBtn.disabled = preview.validCount === 0;
  }

  function openBulkScoreModal(group, subjectIndex) {
    const targetGroup = group || state.gradeGroup || "primary";
    el.bulkScoreGroup.value = targetGroup;
    populateBulkSubjectOptions(targetGroup, subjectIndex || 0);
    el.bulkScoreTextarea.value = "";
    state.bulkPreview = null;
    updateBulkScoreHint();
    refreshBulkPreview();
    openModal(el.bulkScoreModal);
    el.bulkScoreTextarea.focus();
  }

  // ==================== GITHUB SETTINGS & PUBLISH ====================

  function loadGithubSettings() {
    const local = Core.getStorageSafe("local");
    const session = Core.getStorageSafe("session");

    let cfg = Object.assign({}, Core.DEFAULT_GITHUB_CONFIG);
    if (local) {
      try {
        const raw = local.getItem(Core.GITHUB_CONFIG_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          cfg = Object.assign(cfg, parsed);
        }
      } catch (_) {
        // ignore
      }
    }
    el.ghOwner.value = cfg.owner || Core.DEFAULT_GITHUB_CONFIG.owner;
    el.ghRepo.value = cfg.repo || Core.DEFAULT_GITHUB_CONFIG.repo;
    el.ghBranch.value = cfg.branch || Core.DEFAULT_GITHUB_CONFIG.branch;
    el.ghPath.value = cfg.path || Core.DEFAULT_GITHUB_CONFIG.path;

    const localTok = local ? local.getItem(Core.GITHUB_TOKEN_LOCAL_KEY) : "";
    const sessionTok = session ? session.getItem(Core.GITHUB_TOKEN_SESSION_KEY) : "";
    if (localTok) {
      el.ghToken.value = localTok;
      el.ghRememberToken.checked = true;
    } else if (sessionTok) {
      el.ghToken.value = sessionTok;
      el.ghRememberToken.checked = false;
    }
  }

  function saveGithubSettings() {
    const local = Core.getStorageSafe("local");
    const session = Core.getStorageSafe("session");

    if (local) {
      local.setItem(
        Core.GITHUB_CONFIG_KEY,
        JSON.stringify({
          owner: el.ghOwner.value.trim(),
          repo: el.ghRepo.value.trim(),
          branch: el.ghBranch.value.trim(),
          path: el.ghPath.value.trim(),
        })
      );
    }

    const token = el.ghToken.value.trim();
    if (!token) {
      if (local) local.removeItem(Core.GITHUB_TOKEN_LOCAL_KEY);
      if (session) session.removeItem(Core.GITHUB_TOKEN_SESSION_KEY);
    } else if (el.ghRememberToken.checked) {
      if (local) local.setItem(Core.GITHUB_TOKEN_LOCAL_KEY, token);
      if (session) session.removeItem(Core.GITHUB_TOKEN_SESSION_KEY);
    } else {
      if (session) session.setItem(Core.GITHUB_TOKEN_SESSION_KEY, token);
      if (local) local.removeItem(Core.GITHUB_TOKEN_LOCAL_KEY);
    }
  }

  function getGhTargetKey() {
    return `${el.ghOwner.value.trim()}/${el.ghRepo.value.trim()}@${el.ghBranch.value.trim() || "main"}:${
      el.ghPath.value.trim() || "data.js"
    }`;
  }

  function showGhStatus(type, html) {
    el.ghStatusBox.className = `status-box is-${type}`;
    el.ghStatusBox.innerHTML = html;
    el.ghStatusBox.hidden = false;
  }

  function setPublishBusy(busy) {
    state.isPublishing = busy;
    el.ghPublishBtn.disabled = busy;
    el.ghPullBtn.disabled = busy;
    el.ghTestBtn.disabled = busy;
  }

  // ==================== FILE DOWNLOAD & IMPORT ====================

  function triggerDownload(filename, content, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function openImportPreviewModal(importedData, sourceLabel, sourceType) {
    state.pendingImportData = importedData;
    state.pendingImportSource = sourceType || "file";
    const unitLines = Object.keys(importedData.units).map((k) => {
      const u = importedData.units[k];
      return `<div>• Đơn vị <strong>${Core.escapeHtml(u.label)}</strong>: ${u.students.length} học viên · ${u.primarySubjects.length} môn chính (tổng ${Core.formatCredit(u.totalCredits)} HS)</div>`;
    });
    el.importPreviewSummary.innerHTML = `
      <div><strong>Nguồn:</strong> ${Core.escapeHtml(sourceLabel)}</div>
      <div><strong>Thông tin:</strong> Đại đội ${Core.escapeHtml(importedData.meta.classUnit)} · ${Core.escapeHtml(importedData.meta.year)} · Tổng ${importedData.meta.totalStudents} học viên</div>
      ${unitLines.join("")}
    `;
    openModal(el.importModal);
  }

  // ==================== XLSX IMPORT & EXPORT ====================

  function exportCurrentWorkbookXlsx() {
    if (!Xlsx) {
      showToast("Không thể tải bộ xuất Excel (xlsx-io.js).", "error");
      return;
    }
    try {
      const bytes = Xlsx.exportGradeWorkbookXlsx(state.data);
      const stamp = new Date().toISOString().slice(0, 10);
      const safeUnit = String(state.data.meta.classUnit || "diem")
        .replace(/[^A-Za-z0-9_-]+/g, "-")
        .replace(/^-|-$/g, "") || "diem";
      triggerDownload(
        `bang-diem-${safeUnit}-${stamp}.xlsx`,
        bytes,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      );
      showToast("Đã xuất bảng điểm Excel (.xlsx) đầy đủ các đơn vị và sheet Tổng hợp.", "success");
    } catch (err) {
      showToast(`Không thể xuất file Excel: ${err && err.message ? err.message : err}`, "error");
    }
  }

  function formatFileSize(bytes) {
    if (!Number.isFinite(bytes) || bytes < 1024) return `${bytes || 0} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function getSelectedXlsxMode() {
    const checked = el.xlsxModeRadios.find((r) => r.checked);
    return checked ? checked.value : "merge";
  }

  function resetXlsxModalView() {
    state.xlsxImport = null;
    el.xlsxDropzone.hidden = false;
    el.xlsxFileBar.hidden = true;
    el.xlsxParseError.hidden = true;
    el.xlsxParseError.textContent = "";
    el.xlsxPlanWorkspace.hidden = true;
    el.xlsxPlanError.hidden = true;
    el.xlsxSkippedBox.hidden = true;
    el.xlsxSamplesWrap.hidden = true;
    el.xlsxAlertsWrap.hidden = true;
    el.xlsxForceErrorsWrap.hidden = true;
    el.xlsxForceErrorsCheck.checked = false;
    el.xlsxApplyBtn.disabled = true;
    el.xlsxModeRadios.forEach((r) => {
      r.checked = r.value === "merge";
    });
    el.xlsxOptPreserveSec.checked = true;
    el.xlsxOptKeepBlank.checked = false;
    el.xlsxPreserveSecWrap.hidden = false;
  }

  function openXlsxImportModal() {
    if (!Xlsx) {
      showToast("Không thể tải bộ đọc Excel (xlsx-io.js).", "error");
      return;
    }
    resetXlsxModalView();
    openModal(el.xlsxImportModal);
  }

  function computeEffectiveUnitMappings(ctx) {
    const out = {};
    ctx.parsed.units.forEach((u) => {
      const sel = ctx.unitMappings[u.sheetName];
      if (sel === "__custom__") {
        out[u.sheetName] = String(ctx.customKeys[u.sheetName] || "").trim();
      } else {
        out[u.sheetName] = sel;
      }
    });
    return out;
  }

  function refreshXlsxPlanPreview() {
    const ctx = state.xlsxImport;
    if (!ctx || !ctx.parsed || !ctx.parsed.ok) {
      el.xlsxApplyBtn.disabled = true;
      return;
    }

    const mode = getSelectedXlsxMode();
    el.xlsxPreserveSecWrap.hidden = mode === "patch";

    const unitMappings = computeEffectiveUnitMappings(ctx);
    const plan = Xlsx.buildXlsxUpdatePlan(state.data, ctx.parsed, {
      mode,
      preserveSecondaryWhenMissing: el.xlsxOptPreserveSec.checked,
      keepExistingOnBlank: el.xlsxOptKeepBlank.checked,
      unitMappings,
    });
    ctx.plan = plan;

    // Skipped sheets info
    if (ctx.parsed.skippedSheets && ctx.parsed.skippedSheets.length > 0) {
      const items = ctx.parsed.skippedSheets
        .map((s) => `<strong>${Core.escapeHtml(s.sheetName)}</strong> (${Core.escapeHtml(s.reason)})`)
        .join(" · ");
      el.xlsxSkippedBox.innerHTML = `Đã tự động bỏ qua ${ctx.parsed.skippedSheets.length} sheet không phải bảng điểm đơn vị: ${items}`;
      el.xlsxSkippedBox.hidden = false;
    } else {
      el.xlsxSkippedBox.hidden = true;
    }

    // Build mapping & diff table (luôn hiển thị để người dùng sửa mapping ngay cả khi plan đang báo trùng/thiếu khóa)
    const existingKeys = Object.keys(state.data.units);
    const diffBySheet = new Map();
    if (plan.ok && plan.summary) {
      plan.summary.unitDiffs.forEach((d) => diffBySheet.set(d.sheetName, d));
    }

    const rowsHtml = ctx.parsed.units
      .map((u, idx) => {
        const curSel = ctx.unitMappings[u.sheetName] !== undefined ? ctx.unitMappings[u.sheetName] : "";
        const customVal = ctx.customKeys[u.sheetName] || "";
        const diff = diffBySheet.get(u.sheetName);

        const options = [];
        options.push(`<option value="" ${curSel === "" ? "selected" : ""}>— Chọn đơn vị đích —</option>`);
        existingKeys.forEach((k) => {
          const unitObj = state.data.units[k];
          options.push(
            `<option value="${Core.escapeHtml(k)}" ${curSel === k ? "selected" : ""}>Cập nhật: ${Core.escapeHtml(
              unitObj.label
            )} (${unitObj.students.length} HV)</option>`
          );
        });
        if (
          u.suggestedKey &&
          !existingKeys.some((k) => k.toLowerCase() === u.suggestedKey.toLowerCase())
        ) {
          options.push(
            `<option value="${Core.escapeHtml(u.suggestedKey)}" ${
              curSel === u.suggestedKey ? "selected" : ""
            }>+ Tạo đơn vị mới: ${Core.escapeHtml(u.suggestedKey)}</option>`
          );
        }
        options.push(
          `<option value="__custom__" ${curSel === "__custom__" ? "selected" : ""}>+ Tạo đơn vị mới (nhập mã)...</option>`
        );
        options.push(
          `<option value="__skip__" ${curSel === "__skip__" ? "selected" : ""}>Bỏ qua sheet này</option>`
        );

        let actionBadge = `<span class="status-tag tier-neutral">Chờ chọn</span>`;
        let studentCell = `${u.students.length} HV`;
        let subjCell = `${u.primarySubjects.length} môn (${Core.formatCredit(u.totalCredits)} HS)`;
        let changeCell = "—";

        if (diff) {
          if (diff.action === "skip") {
            actionBadge = `<span class="status-tag tier-neutral">Bỏ qua</span>`;
          } else if (diff.action === "create") {
            actionBadge = `<span class="status-tag tier-excellent">Tạo mới</span>`;
            studentCell = `0 → <strong>${diff.newStudentCount}</strong>`;
            subjCell = `${diff.primaryCount} môn · ${Core.formatCredit(diff.newTotalCredits)} HS`;
            changeCell = `<span class="mini-pill tier-excellent">+${diff.addedStudents} HV mới</span>`;
          } else {
            const label = diff.action === "patch" ? "Bổ sung / Ghép" : "Cập nhật";
            actionBadge = `<span class="status-tag tier-good">${label}</span>`;
            const stParts = [];
            if (diff.addedStudents > 0) stParts.push(`+${diff.addedStudents} thêm`);
            if (diff.removedStudents > 0) stParts.push(`-${diff.removedStudents} xóa`);
            studentCell = `${diff.oldStudentCount} → <strong>${diff.newStudentCount}</strong>${
              stParts.length ? `<span class="xlsx-diff-sub">${Core.escapeHtml(stParts.join(", "))}</span>` : ""
            }`;

            const subjNotes = [];
            if (diff.addedSubjects.length > 0) subjNotes.push(`+${diff.addedSubjects.join(", ")}`);
            if (diff.removedSubjects.length > 0) subjNotes.push(`-${diff.removedSubjects.join(", ")}`);
            if (diff.changedCredits.length > 0) {
              subjNotes.push(
                diff.changedCredits
                  .map((c) => `${c.code}: ${Core.formatCredit(c.oldCredit) || "trống"}→${Core.formatCredit(c.newCredit) || "trống"}`)
                  .join(", ")
              );
            }
            if (diff.keptOldSecondary) subjNotes.push("giữ C–H cũ");
            subjCell = `${diff.primaryCount} môn · ${Core.formatCredit(diff.oldTotalCredits)}→<strong>${Core.formatCredit(
              diff.newTotalCredits
            )}</strong> HS${
              subjNotes.length ? `<span class="xlsx-diff-sub">${Core.escapeHtml(subjNotes.join(" · "))}</span>` : ""
            }`;

            changeCell =
              diff.changedCells > 0
                ? `<strong>${diff.changedCells}</strong> ô điểm`
                : `<span style="color:var(--text-muted);">Không đổi ô điểm</span>`;
          }
        }

        const customInputHtml =
          curSel === "__custom__"
            ? `<input type="text" class="text-input mono-input xlsx-custom-key-input" data-xlsx-custom-idx="${idx}" value="${Core.escapeHtml(
                customVal
              )}" placeholder="Nhập mã đơn vị (VD: b10)" maxlength="20" />`
            : "";

        return `
          <tr>
            <td><strong>${Core.escapeHtml(u.sheetName)}</strong></td>
            <td>
              <div class="xlsx-map-cell">
                <select class="select-control xlsx-map-select" data-xlsx-map-idx="${idx}" aria-label="Đơn vị đích cho sheet ${Core.escapeHtml(
                  u.sheetName
                )}">
                  ${options.join("")}
                </select>
                ${customInputHtml}
              </div>
            </td>
            <td>${actionBadge}</td>
            <td class="mono-input">${studentCell}</td>
            <td>${subjCell}</td>
            <td>${changeCell}</td>
          </tr>
        `;
      })
      .join("");

    el.xlsxSheetsTableWrap.innerHTML = `
      <table class="bulk-table">
        <thead>
          <tr>
            <th>Sheet Excel</th>
            <th>Ánh xạ đơn vị đích</th>
            <th>Hành động</th>
            <th>Quân số</th>
            <th>Học phần &amp; Hệ số</th>
            <th>Thay đổi điểm</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;

    if (!plan.ok) {
      el.xlsxSummaryPills.innerHTML = "";
      el.xlsxPlanError.textContent = plan.error;
      el.xlsxPlanError.hidden = false;
      el.xlsxSamplesWrap.hidden = true;
      el.xlsxAlertsWrap.hidden = true;
      el.xlsxForceErrorsWrap.hidden = true;
      el.xlsxApplyBtn.disabled = true;
      return;
    }

    el.xlsxPlanError.hidden = true;
    const s = plan.summary;
    const activeDiffs = s.unitDiffs.filter((d) => d.action !== "skip");

    const pills = [
      `<span class="status-tag tier-good">Áp dụng: ${activeDiffs.length} đơn vị</span>`,
      `<span class="status-tag ${s.totalChangedCells > 0 ? "tier-excellent" : "tier-neutral"}">Thay đổi điểm: ${s.totalChangedCells} ô</span>`,
    ];
    if (s.totalAddedStudents > 0) {
      pills.push(`<span class="status-tag tier-excellent">+${s.totalAddedStudents} học viên mới</span>`);
    }
    if (s.totalRemovedStudents > 0) {
      pills.push(`<span class="status-tag tier-pass">-${s.totalRemovedStudents} học viên bị loại khỏi danh sách</span>`);
    }
    if (s.removedUnits.length > 0) {
      pills.push(`<span class="status-tag tier-fail">Xóa đơn vị: ${Core.escapeHtml(s.removedUnits.join(", "))}</span>`);
    }
    if (s.totalWarnings > 0) {
      pills.push(`<span class="status-tag tier-pass">${s.totalWarnings} lưu ý</span>`);
    }
    if (s.totalErrors > 0) {
      pills.push(`<span class="status-tag tier-fail">${s.totalErrors} ô lỗi dữ liệu</span>`);
    }
    el.xlsxSummaryPills.innerHTML = pills.join("");

    // Sample cell changes
    if (s.sampleChanges.length > 0) {
      const sampleItems = s.sampleChanges
        .map((c) => {
          const oldStr = c.oldVal === null || c.oldVal === undefined ? "—" : Core.formatScore(c.oldVal);
          const newStr = c.newVal === null || c.newVal === undefined ? "—" : Core.formatScore(c.newVal);
          return `<li><code>${Core.escapeHtml(c.unitKey)}</code> · <strong>${Core.escapeHtml(
            c.studentName
          )}</strong> · ${Core.escapeHtml(c.subjectCode)}: <span class="mono-input">${Core.escapeHtml(
            oldStr
          )} → <strong>${Core.escapeHtml(newStr)}</strong></span></li>`;
        })
        .join("");
      const moreNote =
        s.totalChangedCells > s.sampleChanges.length
          ? ` (hiển thị ${s.sampleChanges.length}/${s.totalChangedCells} thay đổi đầu tiên)`
          : "";
      el.xlsxSamplesWrap.innerHTML = `<strong>Xem trước điểm thay đổi${Core.escapeHtml(moreNote)}:</strong><ul class="xlsx-samples-list">${sampleItems}</ul>`;
      el.xlsxSamplesWrap.hidden = false;
    } else {
      el.xlsxSamplesWrap.hidden = true;
    }

    // Warnings & Errors
    const allErrors = [];
    const allWarnings = [];
    activeDiffs.forEach((d) => {
      (d.errors || []).forEach((e) => allErrors.push(`[${d.sheetName}] ${e}`));
      (d.warnings || []).forEach((w) => allWarnings.push(`[${d.sheetName}] ${w}`));
    });

    if (allErrors.length > 0 || allWarnings.length > 0) {
      const parts = [];
      if (allErrors.length > 0) {
        const shownErrs = allErrors.slice(0, 12).map((e) => `<li>${Core.escapeHtml(e)}</li>`).join("");
        const moreErr = allErrors.length > 12 ? `<li>...và ${allErrors.length - 12} lỗi khác.</li>` : "";
        parts.push(`<strong>Phát hiện ${allErrors.length} ô dữ liệu lỗi trong file Excel:</strong><ul>${shownErrs}${moreErr}</ul>`);
      }
      if (allWarnings.length > 0) {
        const shownWarns = allWarnings.slice(0, 8).map((w) => `<li>${Core.escapeHtml(w)}</li>`).join("");
        parts.push(`<strong>Lưu ý:</strong><ul>${shownWarns}</ul>`);
      }
      el.xlsxAlertsWrap.className = `xlsx-alerts-box${allErrors.length > 0 ? " has-errors" : ""}`;
      el.xlsxAlertsWrap.innerHTML = parts.join("");
      el.xlsxAlertsWrap.hidden = false;
    } else {
      el.xlsxAlertsWrap.hidden = true;
    }

    if (allErrors.length > 0) {
      el.xlsxForceErrorsWrap.hidden = false;
      el.xlsxApplyBtn.disabled = !el.xlsxForceErrorsCheck.checked;
    } else {
      el.xlsxForceErrorsWrap.hidden = true;
      el.xlsxForceErrorsCheck.checked = false;
      el.xlsxApplyBtn.disabled = false;
    }
  }

  async function handleXlsxFileSelected(file) {
    if (!file) return;
    if (!Xlsx) {
      showToast("Không thể tải bộ đọc Excel (xlsx-io.js).", "error");
      return;
    }

    if (el.xlsxImportModal.hidden) {
      resetXlsxModalView();
      openModal(el.xlsxImportModal);
    }

    el.xlsxDropzone.hidden = true;
    el.xlsxFileBar.hidden = false;
    el.xlsxFileName.textContent = file.name;
    el.xlsxFileMeta.textContent = `Đang đọc file Excel (${formatFileSize(file.size)})...`;
    el.xlsxParseError.hidden = true;
    el.xlsxPlanWorkspace.hidden = true;
    el.xlsxApplyBtn.disabled = true;

    try {
      const buffer = await file.arrayBuffer();
      const parsed = await Xlsx.parseGradeXlsx(buffer);
      if (!parsed.ok) {
        state.xlsxImport = null;
        el.xlsxFileMeta.textContent = `${formatFileSize(file.size)} · Không thể phân tích cấu trúc bảng điểm`;
        el.xlsxParseError.textContent = parsed.error || "Không thể đọc file Excel (.xlsx).";
        el.xlsxParseError.hidden = false;
        return;
      }

      const existingKeys = Object.keys(state.data.units);
      const unitMappings = {};
      const customKeys = {};
      const genericSheetRe = /^(sheet|trang\s*t[íi]nh)\s*\d+$/i;

      parsed.units.forEach((u) => {
        const cleanName = String(u.sheetName || "").trim();
        let suggested = Xlsx.suggestTargetUnitKey(cleanName, existingKeys);
        // Nếu là file 1 sheet mang tên mặc định "Sheet1" / "Trang tính1" -> tự gợi ý đơn vị đang chọn
        if (
          parsed.units.length === 1 &&
          genericSheetRe.test(cleanName) &&
          !existingKeys.some((k) => k.toLowerCase() === cleanName.toLowerCase()) &&
          state.activeUnit
        ) {
          suggested = state.activeUnit;
        }
        unitMappings[u.sheetName] = suggested;
        customKeys[u.sheetName] = "";
      });

      state.xlsxImport = {
        fileName: file.name,
        fileSize: file.size,
        parsed,
        unitMappings,
        customKeys,
        plan: null,
      };

      const totalSt = parsed.units.reduce((acc, u) => acc + u.students.length, 0);
      el.xlsxFileMeta.textContent = `${formatFileSize(file.size)} · Đọc được ${parsed.units.length} sheet đơn vị (${totalSt} học viên)`;
      el.xlsxForceErrorsCheck.checked = false;
      el.xlsxPlanWorkspace.hidden = false;
      refreshXlsxPlanPreview();
    } catch (err) {
      state.xlsxImport = null;
      el.xlsxFileMeta.textContent = `${formatFileSize(file.size)} · Lỗi đọc file`;
      el.xlsxParseError.textContent = err && err.message ? err.message : "Không thể đọc file Excel đã chọn.";
      el.xlsxParseError.hidden = false;
    }
  }

  // ==================== EVENT LISTENERS ====================

  // Header & Navigation
  el.undoBtn.addEventListener("click", performUndo);
  el.redoBtn.addEventListener("click", performRedo);
  el.quickPublishBtn.addEventListener("click", () => switchTab("publish"));
  el.gotoAddUnitBtn.addEventListener("click", () => {
    switchTab("units");
    el.newUnitKey.focus();
  });

  el.workspaceTabs.forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.getAttribute("data-tab")));
  });

  // Stale draft banner
  el.useFileDataBtn.addEventListener("click", () => {
    Core.clearDraft();
    state.staleDraft = null;
    state.data = Core.cloneData(state.fileData);
    state.currentHash = state.fileHash;
    state.publishedPending = false;
    state.publishedHash = null;
    state.draftSaveFailed = false;
    state.undoStack = [];
    state.redoStack = [];
    renderAll();
    showToast("Đã đồng bộ theo file data.js mới nhất.", "success");
  });

  el.restoreStaleDraftBtn.addEventListener("click", () => {
    if (!state.staleDraft) return;
    const restored = Core.normalizeData(state.staleDraft.data);
    state.staleDraft = null;
    commitMutation(restored, "Đã khôi phục bản nháp cũ từ trình duyệt.", { allowUndo: true });
  });

  // Unit tabs switching
  el.unitTabs.addEventListener("click", (event) => {
    const btn = event.target.closest(".unit-tab");
    if (!btn) return;
    const uKey = btn.getAttribute("data-unit-key");
    if (uKey && hasOwnUnit(uKey) && uKey !== state.activeUnit) {
      state.activeUnit = uKey;
      renderUnitBar();
      renderGradeMatrix();
      renderSubjectsPanel();
    }
  });

  // Tab 1: Filters & Toolbar
  el.studentFilterInput.addEventListener("input", () => {
    state.filterQuery = el.studentFilterInput.value;
    renderGradeMatrix();
  });

  el.tierFilterSelect.addEventListener("change", () => {
    state.filterTier = el.tierFilterSelect.value;
    renderGradeMatrix();
  });

  el.groupPrimaryBtn.addEventListener("click", () => {
    if (state.gradeGroup !== "primary") {
      state.gradeGroup = "primary";
      renderGradeMatrix();
    }
  });

  el.groupSecondaryBtn.addEventListener("click", () => {
    if (state.gradeGroup !== "secondary") {
      state.gradeGroup = "secondary";
      renderGradeMatrix();
    }
  });

  el.addStudentBtn.addEventListener("click", () => openStudentModal("add"));
  el.bulkScoreBtn.addEventListener("click", () => openBulkScoreModal(state.gradeGroup, 0));
  el.importXlsxBtn.addEventListener("click", openXlsxImportModal);
  el.publishImportXlsxBtn.addEventListener("click", openXlsxImportModal);
  el.downloadXlsxBtn.addEventListener("click", exportCurrentWorkbookXlsx);
  el.xlsxDownloadTemplateBtn.addEventListener("click", (event) => {
    event.stopPropagation();
    exportCurrentWorkbookXlsx();
  });

  // XLSX Modal Events
  el.xlsxPickFileBtn.addEventListener("click", (event) => {
    event.stopPropagation();
    el.importXlsxInput.click();
  });
  el.xlsxReselectBtn.addEventListener("click", () => {
    el.importXlsxInput.click();
  });
  el.xlsxDropzone.addEventListener("click", (event) => {
    if (event.target.closest("button")) return;
    el.importXlsxInput.click();
  });
  el.xlsxDropzone.addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      el.importXlsxInput.click();
    }
  });
  el.xlsxDropzone.addEventListener("dragover", (event) => {
    event.preventDefault();
    el.xlsxDropzone.classList.add("is-dragover");
  });
  el.xlsxDropzone.addEventListener("dragleave", () => {
    el.xlsxDropzone.classList.remove("is-dragover");
  });
  el.xlsxDropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    el.xlsxDropzone.classList.remove("is-dragover");
    const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
    if (file) {
      handleXlsxFileSelected(file);
    }
  });

  el.importXlsxInput.addEventListener("change", () => {
    const file = el.importXlsxInput.files && el.importXlsxInput.files[0];
    el.importXlsxInput.value = "";
    if (file) {
      handleXlsxFileSelected(file);
    }
  });

  el.xlsxModeRadios.forEach((radio) => {
    radio.addEventListener("change", refreshXlsxPlanPreview);
  });
  el.xlsxOptPreserveSec.addEventListener("change", refreshXlsxPlanPreview);
  el.xlsxOptKeepBlank.addEventListener("change", refreshXlsxPlanPreview);
  el.xlsxForceErrorsCheck.addEventListener("change", () => {
    if (state.xlsxImport && state.xlsxImport.plan && state.xlsxImport.plan.ok) {
      el.xlsxApplyBtn.disabled = !el.xlsxForceErrorsCheck.checked;
    }
  });

  el.xlsxSheetsTableWrap.addEventListener("change", (event) => {
    const sel = event.target.closest("[data-xlsx-map-idx]");
    if (!sel || !state.xlsxImport) return;
    const idx = Number(sel.getAttribute("data-xlsx-map-idx"));
    const sheetUnit = state.xlsxImport.parsed.units[idx];
    if (!sheetUnit) return;
    state.xlsxImport.unitMappings[sheetUnit.sheetName] = sel.value;
    refreshXlsxPlanPreview();
    if (sel.value === "__custom__") {
      const inp = el.xlsxSheetsTableWrap.querySelector(`[data-xlsx-custom-idx="${idx}"]`);
      if (inp) inp.focus();
    }
  });

  el.xlsxSheetsTableWrap.addEventListener("input", (event) => {
    const inp = event.target.closest("[data-xlsx-custom-idx]");
    if (!inp || !state.xlsxImport) return;
    const idx = Number(inp.getAttribute("data-xlsx-custom-idx"));
    const sheetUnit = state.xlsxImport.parsed.units[idx];
    if (!sheetUnit) return;
    const caret = inp.selectionStart;
    state.xlsxImport.customKeys[sheetUnit.sheetName] = inp.value;
    refreshXlsxPlanPreview();
    const freshInp = el.xlsxSheetsTableWrap.querySelector(`[data-xlsx-custom-idx="${idx}"]`);
    if (freshInp) {
      freshInp.focus();
      if (caret !== null) freshInp.setSelectionRange(caret, caret);
    }
  });

  el.xlsxApplyBtn.addEventListener("click", () => {
    if (!state.xlsxImport || !state.xlsxImport.plan || !state.xlsxImport.plan.ok) return;
    const { data: nextData, summary } = state.xlsxImport.plan;
    if (summary.totalErrors > 0 && !el.xlsxForceErrorsCheck.checked) return;

    const appliedUnits = summary.unitDiffs.filter((d) => d.action !== "skip").map((d) => d.targetKey);
    const fileName = state.xlsxImport.fileName;
    closeModal(el.xlsxImportModal);
    state.xlsxImport = null;

    if (appliedUnits.length === 1 && Core.hasOwn(nextData.units, appliedUnits[0])) {
      state.activeUnit = appliedUnits[0];
    }

    const detail = [
      `${appliedUnits.length} đơn vị (${appliedUnits.join(", ")})`,
      summary.totalChangedCells > 0 ? `${summary.totalChangedCells} ô điểm thay đổi` : null,
      summary.totalAddedStudents > 0 ? `+${summary.totalAddedStudents} HV` : null,
      summary.totalRemovedStudents > 0 ? `-${summary.totalRemovedStudents} HV` : null,
    ]
      .filter(Boolean)
      .join(" · ");

    commitMutation(nextData, `Đã cập nhật từ "${fileName}": ${detail}.`, { allowUndo: true });
  });

  el.exportCsvBtn.addEventListener("click", () => {
    const unit = getActiveUnit();
    if (!unit) return;
    const csv = Core.exportUnitCsv(unit);
    triggerDownload(`bang-diem-${state.data.meta.classUnit}-${unit.label}.csv`, csv, "text/csv;charset=utf-8");
    showToast(`Đã xuất file CSV cho đơn vị ${unit.label}.`, "success");
  });

  // Matrix inline editing & row actions
  el.gradeMatrixWrap.addEventListener("change", (event) => {
    const input = event.target.closest("input.score-cell-input");
    if (input) {
      commitScoreCell(input);
    }
  });

  el.gradeMatrixWrap.addEventListener("input", (event) => {
    const input = event.target.closest("input.score-cell-input");
    if (!input) return;
    delete input.dataset.lastInvalidValue;
    const p = Core.parseScore(input.value);
    input.classList.toggle("is-invalid", !p.ok);
    if (!p.ok) {
      input.title = p.error;
    } else {
      input.removeAttribute("title");
    }
  });

  el.gradeMatrixWrap.addEventListener("keydown", (event) => {
    const input = event.target.closest("input.score-cell-input");
    if (!input) return;
    const rowPos = Number(input.getAttribute("data-row-pos"));
    const subjectIndex = Number(input.getAttribute("data-subject-index"));

    if (event.key === "Enter") {
      event.preventDefault();
      if (commitScoreCell(input)) {
        focusMatrixCell(event.shiftKey ? rowPos - 1 : rowPos + 1, subjectIndex);
      }
    } else if (event.key === "ArrowDown") {
      event.preventDefault();
      if (commitScoreCell(input)) {
        focusMatrixCell(rowPos + 1, subjectIndex);
      }
    } else if (event.key === "ArrowUp") {
      event.preventDefault();
      if (commitScoreCell(input)) {
        focusMatrixCell(rowPos - 1, subjectIndex);
      }
    } else if (event.key === "Escape") {
      const studentIndex = Number(input.getAttribute("data-student-index"));
      const group = input.getAttribute("data-group");
      const unit = getActiveUnit();
      const val = unit.students[studentIndex][group][subjectIndex];
      input.value = val === null || val === undefined ? "" : Core.formatScore(val);
      input.classList.remove("is-invalid");
      input.removeAttribute("title");
      delete input.dataset.lastInvalidValue;
      input.blur();
    }
  });

  el.gradeMatrixWrap.addEventListener("click", (event) => {
    const gotoSubj = event.target.closest("[data-goto-subject]");
    if (gotoSubj) {
      switchTab("subjects");
      return;
    }

    const editBtn = event.target.closest("[data-edit-student]");
    if (editBtn) {
      openStudentModal("edit", Number(editBtn.getAttribute("data-edit-student")));
      return;
    }

    const delBtn = event.target.closest("[data-delete-student]");
    if (delBtn) {
      const idx = Number(delBtn.getAttribute("data-delete-student"));
      const unit = getActiveUnit();
      const student = unit && unit.students[idx];
      if (!student) return;
      openConfirmModal({
        title: "Xóa học viên",
        message: `Bạn có chắc muốn xóa học viên "${student.name}" khỏi đơn vị ${unit.label}? Toàn bộ điểm học phần của học viên này sẽ bị xóa (có thể nhấn Hoàn tác nếu thao tác nhầm).`,
        confirmLabel: "Xóa học viên",
        onConfirm: () => {
          const res = Core.deleteStudent(state.data, state.activeUnit, idx);
          if (!res.ok) {
            showToast(res.error, "error");
            return;
          }
          commitMutation(res.data, `Đã xóa học viên "${student.name}" khỏi đơn vị ${unit.label}.`, {
            allowUndo: true,
          });
        },
      });
    }
  });

  // Tab 2: Primary & Secondary Subjects
  el.addPrimarySubjectForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const code = el.newPrimaryCode.value;
    const credit = el.newPrimaryCredit.value;
    const applyAllUnits = el.newPrimaryAllUnits.checked;
    const res = Core.addPrimarySubject(state.data, state.activeUnit, { code, credit, applyAllUnits });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    el.newPrimaryCode.value = "";
    el.newPrimaryCredit.value = "";
    const msg =
      res.addedUnits.length > 1
        ? `Đã thêm học phần "${code.trim()}" cho các đơn vị: ${res.addedUnits.join(", ")}${res.skippedUnits.length ? ` (bỏ qua ${res.skippedUnits.join(", ")} do đã có)` : ""}.`
        : `Đã thêm học phần "${code.trim()}" vào đơn vị ${res.addedUnits[0]}.`;
    commitMutation(res.data, msg, { allowUndo: true });
    el.newPrimaryCode.focus();
  });

  el.addSecondarySubjectForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const code = el.newSecondaryCode.value;
    const applyAllUnits = el.newSecondaryAllUnits.checked;
    const res = Core.addSecondarySubject(state.data, state.activeUnit, { code, applyAllUnits });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    el.newSecondaryCode.value = "";
    const msg =
      res.addedUnits.length > 1
        ? `Đã thêm môn tham khảo "${code.trim()}" cho: ${res.addedUnits.join(", ")}.`
        : `Đã thêm môn tham khảo "${code.trim()}" vào đơn vị ${res.addedUnits[0]}.`;
    commitMutation(res.data, msg, { allowUndo: true });
    el.newSecondaryCode.focus();
  });

  function updateSubjectDirtyState(group) {
    const unit = getActiveUnit();
    if (!unit) return;
    const isPrimary = group === "primary";
    const container = isPrimary ? el.primarySubjectsList : el.secondarySubjectsList;
    const rowAttr = isPrimary ? "data-primary-subj-row" : "data-secondary-subj-row";
    const rows = Array.from(container.querySelectorAll(`tr[${rowAttr}]`));
    let dirtyCount = 0;

    rows.forEach((row) => {
      const idx = Number(row.getAttribute(rowAttr));
      const codeInp = row.querySelector('[data-field="code"]');
      let isDirty = false;
      if (isPrimary) {
        const subj = unit.primarySubjects[idx];
        const creditInp = row.querySelector('[data-field="credit"]');
        if (subj && codeInp && creditInp) {
          const origCode = subj.code;
          const origCredit = Core.formatCredit(subj.credit);
          isDirty = codeInp.value.trim() !== origCode || creditInp.value.trim() !== origCredit;
        }
      } else {
        const origCode = unit.secondarySubjects[idx];
        if (origCode !== undefined && codeInp) {
          isDirty = codeInp.value.trim() !== origCode;
        }
      }
      row.classList.toggle("is-row-dirty", isDirty);
      if (isDirty) dirtyCount += 1;
    });

    const bar = container.querySelector(`[data-dirty-bar="${group}"]`);
    const textEl = container.querySelector(`[data-dirty-text="${group}"]`);
    if (bar && textEl) {
      bar.hidden = dirtyCount === 0;
      textEl.textContent = `Có ${dirtyCount} học phần đang sửa chưa lưu.`;
    }
  }

  function snapshotUnsavedSubjectRows(group, excludeIdx) {
    const unit = getActiveUnit();
    if (!unit) return [];
    const isPrimary = group === "primary";
    const container = isPrimary ? el.primarySubjectsList : el.secondarySubjectsList;
    const rowAttr = isPrimary ? "data-primary-subj-row" : "data-secondary-subj-row";
    const drafts = [];
    container.querySelectorAll(`tr[${rowAttr}]`).forEach((row) => {
      const idx = Number(row.getAttribute(rowAttr));
      if (idx === excludeIdx) return;
      const codeInp = row.querySelector('[data-field="code"]');
      if (isPrimary) {
        const subj = unit.primarySubjects[idx];
        const creditInp = row.querySelector('[data-field="credit"]');
        if (!subj || !codeInp || !creditInp) return;
        const origCredit = Core.formatCredit(subj.credit);
        if (codeInp.value !== subj.code || creditInp.value !== origCredit) {
          drafts.push({ idx, code: codeInp.value, credit: creditInp.value });
        }
      } else {
        const origCode = unit.secondarySubjects[idx];
        if (origCode === undefined || !codeInp) return;
        if (codeInp.value !== origCode) {
          drafts.push({ idx, code: codeInp.value });
        }
      }
    });
    return drafts;
  }

  function restoreUnsavedSubjectRows(group, drafts) {
    if (!drafts || drafts.length === 0) return;
    const isPrimary = group === "primary";
    const container = isPrimary ? el.primarySubjectsList : el.secondarySubjectsList;
    const rowAttr = isPrimary ? "data-primary-subj-row" : "data-secondary-subj-row";
    drafts.forEach((d) => {
      const row = container.querySelector(`tr[${rowAttr}="${d.idx}"]`);
      if (!row) return;
      const codeInp = row.querySelector('[data-field="code"]');
      if (codeInp) codeInp.value = d.code;
      if (isPrimary) {
        const creditInp = row.querySelector('[data-field="credit"]');
        if (creditInp) creditInp.value = d.credit;
      }
    });
    updateSubjectDirtyState(group);
  }

  function handleSavePrimaryRow(idx, rowEl) {
    const otherDrafts = snapshotUnsavedSubjectRows("primary", idx);
    const secDrafts = snapshotUnsavedSubjectRows("secondary", -1);
    const codeInp = rowEl.querySelector('[data-field="code"]');
    const creditInp = rowEl.querySelector('[data-field="credit"]');
    const res = Core.updatePrimarySubject(state.data, state.activeUnit, idx, {
      code: codeInp.value,
      credit: creditInp.value,
    });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    commitMutation(
      res.data,
      `Đã cập nhật học phần "${codeInp.value.trim()}" và tính lại Điểm TB cho toàn bộ đơn vị ${state.activeUnit}.`,
      { allowUndo: true }
    );
    restoreUnsavedSubjectRows("primary", otherDrafts);
    restoreUnsavedSubjectRows("secondary", secDrafts);
  }

  function handleSaveAllPrimaryRows() {
    const secDrafts = snapshotUnsavedSubjectRows("secondary", -1);
    const rows = Array.from(el.primarySubjectsList.querySelectorAll("tr[data-primary-subj-row]"));
    const items = rows.map((row) => ({
      code: row.querySelector('[data-field="code"]').value,
      credit: row.querySelector('[data-field="credit"]').value,
    }));
    const res = Core.updateAllPrimarySubjects(state.data, state.activeUnit, items);
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    commitMutation(
      res.data,
      `Đã lưu tất cả thay đổi học phần chính & tính lại Điểm TB cho đơn vị ${state.activeUnit}.`,
      { allowUndo: true }
    );
    restoreUnsavedSubjectRows("secondary", secDrafts);
  }

  function handleSaveSecondaryRow(idx, rowEl) {
    const priDrafts = snapshotUnsavedSubjectRows("primary", -1);
    const otherDrafts = snapshotUnsavedSubjectRows("secondary", idx);
    const codeInp = rowEl.querySelector('[data-field="code"]');
    const res = Core.updateSecondarySubject(state.data, state.activeUnit, idx, { code: codeInp.value });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    commitMutation(res.data, `Đã cập nhật môn tham khảo "${codeInp.value.trim()}".`, { allowUndo: true });
    restoreUnsavedSubjectRows("primary", priDrafts);
    restoreUnsavedSubjectRows("secondary", otherDrafts);
  }

  function handleSaveAllSecondaryRows() {
    const priDrafts = snapshotUnsavedSubjectRows("primary", -1);
    const rows = Array.from(el.secondarySubjectsList.querySelectorAll("tr[data-secondary-subj-row]"));
    const codes = rows.map((row) => row.querySelector('[data-field="code"]').value);
    const res = Core.updateAllSecondarySubjects(state.data, state.activeUnit, codes);
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    commitMutation(res.data, `Đã lưu tất cả thay đổi môn tham khảo cho đơn vị ${state.activeUnit}.`, {
      allowUndo: true,
    });
    restoreUnsavedSubjectRows("primary", priDrafts);
  }

  el.primarySubjectsList.addEventListener("input", () => updateSubjectDirtyState("primary"));
  el.secondarySubjectsList.addEventListener("input", () => updateSubjectDirtyState("secondary"));

  el.primarySubjectsList.addEventListener("click", (event) => {
    const saveAllBtn = event.target.closest("[data-save-all-primary]");
    if (saveAllBtn) {
      handleSaveAllPrimaryRows();
      return;
    }
    const moveBtn = event.target.closest("[data-move-subj='primary']");
    if (moveBtn) {
      const from = Number(moveBtn.getAttribute("data-from"));
      const to = Number(moveBtn.getAttribute("data-to"));
      const res = Core.movePrimarySubject(state.data, state.activeUnit, from, to);
      if (res.ok) {
        commitMutation(res.data, "Đã cập nhật thứ tự học phần.", { allowUndo: true });
      }
      return;
    }

    const saveBtn = event.target.closest("[data-save-primary]");
    if (saveBtn) {
      const idx = Number(saveBtn.getAttribute("data-save-primary"));
      const rowEl = saveBtn.closest("tr");
      handleSavePrimaryRow(idx, rowEl);
      return;
    }

    const pasteBtn = event.target.closest("[data-quick-paste='primary']");
    if (pasteBtn) {
      openBulkScoreModal("primary", Number(pasteBtn.getAttribute("data-subj-index")));
      return;
    }

    const delBtn = event.target.closest("[data-delete-primary]");
    if (delBtn) {
      const idx = Number(delBtn.getAttribute("data-delete-primary"));
      const unit = getActiveUnit();
      const subj = unit && unit.primarySubjects[idx];
      if (!subj) return;
      const scoredCount = unit.students.filter((st) => st.primary[idx] !== null && st.primary[idx] !== undefined).length;
      openConfirmModal({
        title: `Xóa học phần ${subj.code}`,
        message: `Xóa học phần "${subj.code}" khỏi đơn vị ${unit.label} sẽ xóa điểm môn này của ${scoredCount}/${unit.students.length} học viên và tự động tính lại Điểm TB toàn đơn vị. Bạn có chắc muốn tiếp tục?`,
        confirmLabel: "Xóa học phần",
        onConfirm: () => {
          const res = Core.deletePrimarySubject(state.data, state.activeUnit, idx);
          if (!res.ok) {
            showToast(res.error, "error");
            return;
          }
          commitMutation(res.data, `Đã xóa học phần "${subj.code}" khỏi đơn vị ${unit.label}.`, { allowUndo: true });
        },
      });
    }
  });

  el.primarySubjectsList.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      const row = event.target.closest("tr[data-primary-subj-row]");
      if (row) {
        event.preventDefault();
        handleSavePrimaryRow(Number(row.getAttribute("data-primary-subj-row")), row);
      }
    }
  });

  el.secondarySubjectsList.addEventListener("click", (event) => {
    const saveAllBtn = event.target.closest("[data-save-all-secondary]");
    if (saveAllBtn) {
      handleSaveAllSecondaryRows();
      return;
    }
    const moveBtn = event.target.closest("[data-move-subj='secondary']");
    if (moveBtn) {
      const from = Number(moveBtn.getAttribute("data-from"));
      const to = Number(moveBtn.getAttribute("data-to"));
      const res = Core.moveSecondarySubject(state.data, state.activeUnit, from, to);
      if (res.ok) {
        commitMutation(res.data, "Đã cập nhật thứ tự môn tham khảo.", { allowUndo: true });
      }
      return;
    }

    const saveBtn = event.target.closest("[data-save-secondary]");
    if (saveBtn) {
      const idx = Number(saveBtn.getAttribute("data-save-secondary"));
      handleSaveSecondaryRow(idx, saveBtn.closest("tr"));
      return;
    }

    const pasteBtn = event.target.closest("[data-quick-paste='secondary']");
    if (pasteBtn) {
      openBulkScoreModal("secondary", Number(pasteBtn.getAttribute("data-subj-index")));
      return;
    }

    const delBtn = event.target.closest("[data-delete-secondary]");
    if (delBtn) {
      const idx = Number(delBtn.getAttribute("data-delete-secondary"));
      const unit = getActiveUnit();
      const code = unit && unit.secondarySubjects[idx];
      if (code === undefined) return;
      openConfirmModal({
        title: `Xóa môn tham khảo ${code}`,
        message: `Xóa môn tham khảo "${code}" khỏi nhóm cột C–H của đơn vị ${unit.label}? Điểm tham khảo của ${unit.students.length} học viên ở môn này sẽ bị xóa (không ảnh hưởng Điểm TB).`,
        confirmLabel: "Xóa môn tham khảo",
        onConfirm: () => {
          const res = Core.deleteSecondarySubject(state.data, state.activeUnit, idx);
          if (!res.ok) {
            showToast(res.error, "error");
            return;
          }
          commitMutation(res.data, `Đã xóa môn tham khảo "${code}" khỏi đơn vị ${unit.label}.`, { allowUndo: true });
        },
      });
    }
  });

  el.secondarySubjectsList.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      const row = event.target.closest("tr[data-secondary-subj-row]");
      if (row) {
        event.preventDefault();
        handleSaveSecondaryRow(Number(row.getAttribute("data-secondary-subj-row")), row);
      }
    }
  });

  // Tab 3: Units & Meta
  el.metaForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const res = Core.updateMeta(state.data, {
      classUnit: el.metaClassUnit.value,
      year: el.metaYear.value,
    });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    commitMutation(res.data, "Đã cập nhật thông tin chung đại đội.", { allowUndo: true });
  });

  el.addUnitForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const res = Core.addUnit(state.data, {
      key: el.newUnitKey.value,
      title: el.newUnitTitle.value,
      copySubjectsFrom: el.newUnitCopyFrom.value,
    });
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    el.newUnitKey.value = "";
    el.newUnitTitle.value = "";
    state.activeUnit = res.unitKey;
    commitMutation(res.data, `Đã tạo đơn vị mới "${res.unitKey}".`, { allowUndo: true });
  });

  el.unitsManagementList.addEventListener("click", (event) => {
    const openBtn = event.target.closest("[data-open-unit]");
    if (openBtn) {
      const targetUnit = openBtn.getAttribute("data-open-unit");
      if (hasOwnUnit(targetUnit)) {
        state.activeUnit = targetUnit;
        renderUnitBar();
        switchTab("grades");
      }
      return;
    }

    const saveBtn = event.target.closest("[data-save-unit-title]");
    if (saveBtn) {
      const uKey = saveBtn.getAttribute("data-save-unit-title");
      const wrap = saveBtn.closest("[data-unit-manage]");
      const titleInput = wrap.querySelector("[data-unit-title-input]");
      const res = Core.updateUnit(state.data, uKey, { title: titleInput.value });
      if (!res.ok) {
        showToast(res.error, "error");
        return;
      }
      commitMutation(res.data, `Đã cập nhật tên hiển thị đơn vị ${uKey}.`, { allowUndo: true });
      return;
    }

    const delBtn = event.target.closest("[data-delete-unit]");
    if (delBtn) {
      const uKey = delBtn.getAttribute("data-delete-unit");
      const unit = hasOwnUnit(uKey) ? state.data.units[uKey] : null;
      if (!unit) return;
      const needsTyping = unit.students.length > 0 ? uKey : null;
      openConfirmModal({
        title: `Xóa toàn bộ đơn vị ${unit.label}`,
        message: `Đơn vị ${unit.label} (${unit.title}) hiện có ${unit.students.length} học viên và ${unit.primarySubjects.length} học phần. Xóa đơn vị sẽ xóa toàn bộ dữ liệu thuộc đơn vị này.`,
        confirmLabel: `Xóa đơn vị ${unit.label}`,
        expectedText: needsTyping,
        onConfirm: () => {
          const res = Core.deleteUnit(state.data, uKey);
          if (!res.ok) {
            showToast(res.error, "error");
            return;
          }
          commitMutation(res.data, `Đã xóa đơn vị "${unit.label}".`, { allowUndo: true });
        },
      });
    }
  });

  el.unitsManagementList.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      const titleInput = event.target.closest("[data-unit-title-input]");
      if (titleInput) {
        event.preventDefault();
        const wrap = titleInput.closest("[data-unit-manage]");
        const saveBtn = wrap && wrap.querySelector("[data-save-unit-title]");
        if (saveBtn) saveBtn.click();
      }
    }
  });

  // Tab 4: GitHub Publish & Offline Backup
  el.toggleTokenVisBtn.addEventListener("click", () => {
    const hidden = el.ghToken.type === "password";
    el.ghToken.type = hidden ? "text" : "password";
    el.toggleTokenVisBtn.textContent = hidden ? "Ẩn" : "Hiện";
  });

  el.clearTokenBtn.addEventListener("click", () => {
    const local = Core.getStorageSafe("local");
    const session = Core.getStorageSafe("session");
    if (local) local.removeItem(Core.GITHUB_TOKEN_LOCAL_KEY);
    if (session) session.removeItem(Core.GITHUB_TOKEN_SESSION_KEY);
    el.ghToken.value = "";
    el.ghRememberToken.checked = false;
    showToast("Đã xóa GitHub Token khỏi trình duyệt.", "info");
  });

  el.ghRememberToken.addEventListener("change", saveGithubSettings);

  el.ghTestBtn.addEventListener("click", async () => {
    if (state.isPublishing) return;
    saveGithubSettings();
    setPublishBusy(true);
    showGhStatus("info", "Đang kiểm tra kết nối tới GitHub...");
    const res = await Core.githubFetchFile({
      owner: el.ghOwner.value,
      repo: el.ghRepo.value,
      branch: el.ghBranch.value,
      path: el.ghPath.value,
      token: el.ghToken.value,
    });
    setPublishBusy(false);
    if (!res.ok) {
      showGhStatus("error", Core.escapeHtml(res.error));
      return;
    }
    state.remoteSha = res.sha;
    state.remoteShaTarget = getGhTargetKey();
    const shortSha = String(res.sha || "").slice(0, 10) || "—";
    showGhStatus(
      "success",
      `Kết nối thành công tới <strong>${Core.escapeHtml(el.ghOwner.value.trim())}/${Core.escapeHtml(
        el.ghRepo.value.trim()
      )}</strong> (nhánh <code>${Core.escapeHtml(el.ghBranch.value.trim() || "main")}</code>). SHA hiện tại: <code>${Core.escapeHtml(
        shortSha
      )}</code>.`
    );
  });

  el.ghPullBtn.addEventListener("click", async () => {
    if (state.isPublishing) return;
    saveGithubSettings();
    setPublishBusy(true);
    showGhStatus("info", "Đang tải file data.js mới nhất từ GitHub...");
    const res = await Core.githubFetchFile({
      owner: el.ghOwner.value,
      repo: el.ghRepo.value,
      branch: el.ghBranch.value,
      path: el.ghPath.value,
      token: el.ghToken.value,
    });
    setPublishBusy(false);
    if (!res.ok) {
      showGhStatus("error", Core.escapeHtml(res.error));
      return;
    }
    const parsed = Core.parseImportedFile(res.content);
    if (!parsed.ok) {
      showGhStatus("error", `Không thể đọc file data.js từ GitHub: ${Core.escapeHtml(parsed.error)}`);
      return;
    }
    state.remoteSha = res.sha;
    state.remoteShaTarget = getGhTargetKey();
    const shortSha = String(res.sha || "").slice(0, 10) || "—";
    showGhStatus("success", `Đã tải xong data.js từ GitHub (SHA: <code>${Core.escapeHtml(shortSha)}</code>).`);
    openImportPreviewModal(
      parsed.data,
      `GitHub (${el.ghOwner.value.trim()}/${el.ghRepo.value.trim()}@${el.ghBranch.value.trim() || "main"})`,
      "github"
    );
  });

  el.ghForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (state.isPublishing) return;
    saveGithubSettings();

    const owner = el.ghOwner.value.trim();
    const repo = el.ghRepo.value.trim();
    const branch = el.ghBranch.value.trim() || "main";
    const path = el.ghPath.value.trim() || "data.js";
    if (!owner || !repo || !path) {
      showGhStatus("error", "Vui lòng nhập đầy đủ Chủ sở hữu (Owner), Repository và đường dẫn file.");
      return;
    }

    const token = el.ghToken.value.trim();
    if (!token) {
      showGhStatus("error", "Vui lòng nhập GitHub Personal Access Token để xuất bản lên GitHub.");
      el.ghToken.focus();
      return;
    }

    setPublishBusy(true);
    showGhStatus("info", "Đang tạo file data.js và đẩy commit lên GitHub...");

    const content = Core.serializeDataJs(state.data);
    const message = el.ghCommitMsg.value.trim() || `Cập nhật bảng điểm ${state.data.meta.classUnit}`;

    // Luôn lấy SHA mới nhất nếu chưa có hoặc đã đổi target (owner/repo/branch/path)
    const targetKey = getGhTargetKey();
    let targetSha = state.remoteShaTarget === targetKey ? state.remoteSha : null;
    if (!targetSha) {
      const check = await Core.githubFetchFile({ owner, repo, branch, path, token });
      if (!check.ok) {
        setPublishBusy(false);
        showGhStatus("error", Core.escapeHtml(check.error));
        return;
      }
      targetSha = check.sha;
    }

    const res = await Core.githubPublishFile({
      owner,
      repo,
      branch,
      path,
      token,
      content,
      message,
      sha: targetSha,
    });

    setPublishBusy(false);

    if (!res.ok) {
      if (res.status === 409 || res.status === 422) {
        state.remoteSha = null;
        state.remoteShaTarget = null;
      }
      showGhStatus("error", Core.escapeHtml(res.error));
      return;
    }

    state.remoteSha = res.sha || null;
    state.remoteShaTarget = res.sha ? targetKey : null;
    state.publishedHash = Core.computeDataHash(state.data);
    state.publishedAt = new Date().toISOString();
    state.publishedPending = state.publishedHash !== state.fileHash;
    persistDraft();
    renderHeaderStatus();
    renderDraftInfo();

    const pagesUrl = `https://${encodeURIComponent(owner)}.github.io/${encodeURIComponent(repo)}/`;
    const safeCommitUrl =
      res.commitUrl && /^https?:\/\//i.test(String(res.commitUrl)) ? String(res.commitUrl) : null;
    const commitLink = safeCommitUrl
      ? ` <a href="${Core.escapeHtml(safeCommitUrl)}" target="_blank" rel="noopener noreferrer">Xem commit trên GitHub ↗</a>`
      : "";

    showGhStatus(
      "success",
      `<strong>Xuất bản thành công!</strong> File <code>${Core.escapeHtml(path)}</code> đã được đẩy lên nhánh <code>${Core.escapeHtml(
        branch
      )}</code>.${commitLink}<br/>GitHub Pages sẽ tự động cập nhật sau ~1–2 phút tại <a href="${Core.escapeHtml(
        pagesUrl
      )}" target="_blank" rel="noopener noreferrer">${Core.escapeHtml(pagesUrl)}</a>.`
    );
    showToast("Đã xuất bản dữ liệu mới lên GitHub!", "success");
  });

  // Offline Export / Copy / Import / Reset
  el.downloadDataJsBtn.addEventListener("click", () => {
    const content = Core.serializeDataJs(state.data);
    triggerDownload("data.js", content, "application/javascript;charset=utf-8");
    showToast("Đã tải file data.js sẵn sàng thay thế lên GitHub.", "success");
  });

  el.copyDataJsBtn.addEventListener("click", async () => {
    const content = Core.serializeDataJs(state.data);
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(content);
      } else {
        const ta = document.createElement("textarea");
        ta.value = content;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const copied = document.execCommand("copy");
        ta.remove();
        if (!copied) {
          throw new Error("Trình duyệt từ chối quyền sao chép.");
        }
      }
      showToast("Đã sao chép toàn bộ nội dung data.js vào clipboard.", "success");
    } catch (err) {
      showToast(`Không thể sao chép tự động: ${err.message}`, "error");
    }
  });

  el.downloadJsonBtn.addEventListener("click", () => {
    const stamp = new Date().toISOString().slice(0, 10);
    const json = JSON.stringify(Core.normalizeData(state.data), null, 2);
    triggerDownload(`backup-diem-${state.data.meta.classUnit}-${stamp}.json`, json, "application/json;charset=utf-8");
    showToast("Đã xuất file sao lưu JSON.", "success");
  });

  el.importFileInput.addEventListener("change", () => {
    const file = el.importFileInput.files && el.importFileInput.files[0];
    el.importFileInput.value = "";
    if (!file) return;

    if (/\.xlsx$/i.test(file.name) || file.type === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") {
      handleXlsxFileSelected(file);
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      const parsed = Core.parseImportedFile(String(reader.result || ""));
      if (!parsed.ok) {
        showToast(`File không hợp lệ: ${parsed.error}`, "error", { duration: 6000 });
        return;
      }
      openImportPreviewModal(parsed.data, file.name, "file");
    };
    reader.onerror = () => {
      showToast("Không thể đọc file đã chọn.", "error");
    };
    reader.readAsText(file, "utf-8");
  });

  el.importModalOk.addEventListener("click", () => {
    if (!state.pendingImportData) return;
    const imported = state.pendingImportData;
    const sourceType = state.pendingImportSource;
    state.pendingImportData = null;
    state.pendingImportSource = null;
    closeModal(el.importModal);
    if (sourceType === "github") {
      const h = Core.computeDataHash(imported);
      state.publishedHash = h;
      state.publishedAt = new Date().toISOString();
      state.publishedPending = h !== state.fileHash;
    }
    commitMutation(
      imported,
      sourceType === "github"
        ? "Đã đồng bộ dữ liệu mới nhất từ GitHub."
        : "Đã nhập dữ liệu mới thành công.",
      { allowUndo: true }
    );
  });

  el.resetDraftBtn.addEventListener("click", () => {
    openConfirmModal({
      title: "Hủy bản nháp cục bộ",
      message: "Toàn bộ các thay đổi chưa xuất bản trên trình duyệt này sẽ bị xóa và khôi phục về đúng dữ liệu trong file data.js gốc hiện tại.",
      confirmLabel: "Hủy bản nháp",
      onConfirm: () => {
        Core.clearDraft();
        state.publishedPending = false;
        state.publishedHash = null;
        commitMutation(Core.cloneData(state.fileData), "Đã khôi phục về dữ liệu data.js gốc.", { allowUndo: true });
      },
    });
  });

  // Student Modal Events
  el.modeSingleBtn.addEventListener("click", () => setStudentAddMode("single"));
  el.modeBulkBtn.addEventListener("click", () => setStudentAddMode("bulk"));
  el.studentModalName.addEventListener("input", checkDuplicateStudentName);
  el.studentModalUnit.addEventListener("change", updateModalGpaPreview);
  el.studentPrimaryInputs.addEventListener("input", updateModalGpaPreview);
  el.studentSecondaryInputs.addEventListener("input", (event) => {
    const inp = event.target.closest("input[data-secondary-idx]");
    if (!inp) return;
    const p = Core.parseScore(inp.value);
    inp.classList.toggle("is-invalid", !p.ok);
  });

  el.studentSingleForm.addEventListener("submit", (event) => {
    event.preventDefault();
    el.studentModalError.hidden = true;
    if (!state.editingStudent) return;

    const name = el.studentModalName.value.trim();
    const aliases = el.studentModalAliases.value;
    const primaryVals = Array.from(el.studentPrimaryInputs.querySelectorAll("input[data-primary-idx]")).map(
      (i) => i.value
    );
    const secondaryVals = Array.from(el.studentSecondaryInputs.querySelectorAll("input[data-secondary-idx]")).map(
      (i) => i.value
    );

    if (state.editingStudent.mode === "add") {
      const res = Core.addStudent(state.data, state.activeUnit, {
        name,
        aliases,
        primary: primaryVals,
        secondary: secondaryVals,
      });
      if (!res.ok) {
        el.studentModalError.textContent = res.error;
        el.studentModalError.hidden = false;
        return;
      }
      closeModal(el.studentModal);
      commitMutation(res.data, `Đã thêm học viên "${name}" vào đơn vị ${state.activeUnit}.`, { allowUndo: true });
      return;
    }

    // Edit mode (+ optional transfer)
    const { unitKey, studentIndex } = state.editingStudent;
    const upd = Core.updateStudent(state.data, unitKey, studentIndex, {
      name,
      aliases,
      primary: primaryVals,
      secondary: secondaryVals,
    });
    if (!upd.ok) {
      el.studentModalError.textContent = upd.error;
      el.studentModalError.hidden = false;
      return;
    }

    let finalData = upd.data;
    let msg = `Đã cập nhật thông tin và điểm của "${name}".`;
    const targetUnitKey = !el.studentTransferRow.hidden ? el.studentModalUnit.value : unitKey;

    if (targetUnitKey && targetUnitKey !== unitKey) {
      const moved = Core.moveStudentToUnit(finalData, unitKey, studentIndex, targetUnitKey);
      if (!moved.ok) {
        el.studentModalError.textContent = moved.error;
        el.studentModalError.hidden = false;
        return;
      }
      finalData = moved.data;
      msg = `Đã cập nhật và chuyển "${name}" từ đơn vị ${unitKey} sang ${targetUnitKey}.`;
    }

    closeModal(el.studentModal);
    commitMutation(finalData, msg, { allowUndo: true });
  });

  el.studentBulkForm.addEventListener("submit", (event) => {
    event.preventDefault();
    el.studentBulkError.hidden = true;
    const res = Core.bulkAddStudents(state.data, state.activeUnit, el.studentBulkTextarea.value);
    if (!res.ok) {
      el.studentBulkError.textContent = res.error;
      el.studentBulkError.hidden = false;
      return;
    }
    closeModal(el.studentModal);
    commitMutation(res.data, `Đã thêm ${res.addedCount} học viên vào đơn vị ${state.activeUnit}.`, { allowUndo: true });
  });

  // Bulk Score Modal Events
  el.bulkScoreGroup.addEventListener("change", () => {
    populateBulkSubjectOptions(el.bulkScoreGroup.value, 0);
    refreshBulkPreview();
  });
  el.bulkScoreSubject.addEventListener("change", refreshBulkPreview);
  el.bulkScoreMode.addEventListener("change", () => {
    updateBulkScoreHint();
    refreshBulkPreview();
  });
  el.bulkScoreTextarea.addEventListener("input", refreshBulkPreview);

  el.bulkScoreApplyBtn.addEventListener("click", () => {
    if (!state.bulkPreview || el.bulkScoreSubject.value === "") return;
    const group = el.bulkScoreGroup.value;
    const subjIdx = Number(el.bulkScoreSubject.value);
    const res = Core.applyBulkScores(state.data, state.activeUnit, group, subjIdx, state.bulkPreview.rows);
    if (!res.ok) {
      showToast(res.error, "error");
      return;
    }
    const unit = state.data.units[state.activeUnit];
    const subjName = group === "primary" ? unit.primarySubjects[subjIdx].code : unit.secondarySubjects[subjIdx];
    closeModal(el.bulkScoreModal);
    commitMutation(
      res.data,
      `Đã cập nhật điểm môn "${subjName}" cho ${res.updatedCount} học viên tại đơn vị ${state.activeUnit}.`,
      { allowUndo: true }
    );
  });

  // Confirm Modal Events
  el.confirmTypeInput.addEventListener("input", () => {
    if (!state.confirmAction || !state.confirmAction.expectedText) return;
    el.confirmModalOk.disabled = el.confirmTypeInput.value.trim() !== state.confirmAction.expectedText;
  });

  el.confirmModalOk.addEventListener("click", () => {
    if (!state.confirmAction) return;
    if (
      state.confirmAction.expectedText &&
      el.confirmTypeInput.value.trim() !== state.confirmAction.expectedText
    ) {
      return;
    }
    const fn = state.confirmAction.onConfirm;
    state.confirmAction = null;
    closeModal(el.confirmModal);
    if (typeof fn === "function") fn();
  });

  // Close Modals (button / backdrop / Escape)
  document.querySelectorAll("[data-close-modal]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const id = btn.getAttribute("data-close-modal");
      const target = document.getElementById(id);
      if (target) closeModal(target);
    });
  });

  [el.studentModal, el.bulkScoreModal, el.confirmModal, el.importModal, el.xlsxImportModal].forEach((modal) => {
    modal.addEventListener("click", (event) => {
      if (event.target === modal) {
        closeModal(modal);
      }
    });
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      const modals = [el.confirmModal, el.importModal, el.xlsxImportModal, el.bulkScoreModal, el.studentModal];
      for (const m of modals) {
        if (!m.hidden) {
          closeModal(m);
          return;
        }
      }
      return;
    }

    if (isAnyModalOpen()) {
      return;
    }

    const activeTag = document.activeElement ? document.activeElement.tagName : "";
    const inEditable = activeTag === "INPUT" || activeTag === "TEXTAREA" || activeTag === "SELECT";
    if (!inEditable && (event.ctrlKey || event.metaKey)) {
      if (event.key.toLowerCase() === "z" && !event.shiftKey) {
        event.preventDefault();
        performUndo();
      } else if (event.key.toLowerCase() === "y" || (event.key.toLowerCase() === "z" && event.shiftKey)) {
        event.preventDefault();
        performRedo();
      }
    }
  });

  window.addEventListener("beforeunload", (event) => {
    if (state.isPublishing || state.draftSaveFailed) {
      event.preventDefault();
      event.returnValue = "";
    }
  });

  // Init
  loadGithubSettings();
  renderAll();
})();