(function () {
  "use strict";

  const Core = window.GradeCore;
  if (!window.GRADE_DATA || !window.GRADE_DATA.units) {
    console.error("Không thể tải dữ liệu điểm học phần.");
    return;
  }

  let forceFileData = false;
  let DATA = null;
  let activeSource = "file";

  const form = document.getElementById("lookup-form");
  const unitSelectorEl = document.getElementById("unit-selector");
  const headerUnitBadgeEl = document.getElementById("header-unit-badge");
  const siteKickerEl = document.getElementById("site-kicker");
  const scaleTitleEl = document.getElementById("scale-title");
  const footerDescEl = document.getElementById("footer-desc");
  const draftBannerEl = document.getElementById("draft-preview-banner");
  const draftBannerTitleEl = document.getElementById("draft-banner-title");
  const draftBannerDescEl = document.getElementById("draft-banner-desc");
  const viewPublishedBtn = document.getElementById("view-published-btn");
  const nameInput = document.getElementById("student-name");
  const clearInputBtn = document.getElementById("clear-input-btn");
  const feedbackEl = document.getElementById("form-feedback");
  const matchesPanel = document.getElementById("matches-panel");
  const resultPanel = document.getElementById("result-panel");

  const normalizeText = Core
    ? Core.normalizeText
    : function (str) {
        return String(str || "")
          .normalize("NFC")
          .toLowerCase()
          .replace(/đ/g, "d")
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .replace(/[.,\-_/]+/g, " ")
          .replace(/\s+/g, " ")
          .trim();
      };

  const normalizeStrict = Core
    ? Core.normalizeStrict
    : function (str) {
        return String(str || "")
          .normalize("NFC")
          .toLowerCase()
          .replace(/[.,]+/g, " ")
          .replace(/\s+/g, " ")
          .trim();
      };

  const escapeHtml = Core
    ? Core.escapeHtml
    : function (str) {
        return String(str)
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;")
          .replace(/"/g, "&quot;")
          .replace(/'/g, "&#39;");
      };

  const formatScore = Core
    ? Core.formatScore
    : function (val) {
        if (val === null || val === undefined) return null;
        return Number(val).toFixed(1);
      };

  const formatCredit = Core
    ? Core.formatCredit
    : function (val) {
        if (val === null || val === undefined) return "";
        return String(val);
      };

  const formatGpa = Core
    ? Core.formatGpa
    : function (val) {
        if (val === null || val === undefined) return "—";
        return Number(val).toFixed(2);
      };

  const getTier = Core
    ? Core.getTier
    : function (score) {
        if (score === null || score === undefined) return { key: "neutral", label: "Chưa có điểm" };
        if (score < 5.0) return { key: "fail", label: "Không đạt" };
        if (score < 7.0) return { key: "pass", label: "Đạt" };
        if (score < 8.0) return { key: "good", label: "Khá" };
        return { key: "excellent", label: "Giỏi" };
      };

  const hasOwnUnit = (key) =>
    Boolean(DATA && DATA.units && key) && Object.prototype.hasOwnProperty.call(DATA.units, key);

  function formatUnitDisplay(unit, unitKey) {
    const label = (unit && unit.label) || unitKey || "";
    const title = (unit && unit.title) ? String(unit.title).trim() : "";
    if (!title) return `Đơn vị ${label}`;
    if (title.toLowerCase().includes(label.toLowerCase())) {
      return title;
    }
    return `${title} (${label})`;
  }

  function loadData() {
    if (Core && !forceFileData) {
      const resolved = Core.resolveActiveData(window.GRADE_DATA);
      DATA = resolved.data;
      activeSource = resolved.source;
    } else {
      DATA = Core ? Core.normalizeData(window.GRADE_DATA) : window.GRADE_DATA;
      activeSource = "file";
    }
    syncChromeFromData();
  }

  function syncChromeFromData() {
    const unitKeys = Object.keys(DATA.units);
    const prevSelected = getSelectedUnit();

    if (siteKickerEl && DATA.meta) {
      siteKickerEl.textContent = `ĐẠI ĐỘI ${DATA.meta.classUnit} · ${DATA.meta.year.toUpperCase()}`;
      document.title = `Tra cứu điểm học phần — Đại đội ${DATA.meta.classUnit}`;
    }

    if (scaleTitleEl && DATA.meta) {
      scaleTitleEl.textContent = `Quy ước xếp loại (${DATA.meta.classUnit}):`;
    }

    if (headerUnitBadgeEl) {
      headerUnitBadgeEl.innerHTML = unitKeys
        .map((k) => `<span>${escapeHtml(DATA.units[k].label || k)}</span>`)
        .join('<span class="dot">·</span>');
    }

    if (footerDescEl && DATA.meta) {
      const labels = unitKeys.map((k) => DATA.units[k].label || k).join(", ");
      footerDescEl.textContent = `Cổng tra cứu điểm học phần cá nhân · Đại đội ${DATA.meta.classUnit} (${labels}) · Dữ liệu đồng bộ từ bảng điểm ${DATA.meta.year}.`;
    }

    if (unitSelectorEl) {
      unitSelectorEl.innerHTML = unitKeys
        .map((k) => {
          const u = DATA.units[k];
          const checked = k === prevSelected ? "checked" : "";
          const tip = u.title ? ` title="${escapeHtml(u.title)}"` : "";
          return `
            <label class="unit-option"${tip}>
              <input type="radio" name="unit" value="${escapeHtml(k)}" ${checked} />
              <span class="unit-pill">${escapeHtml(u.label || k)}</span>
            </label>
          `;
        })
        .join("");

      unitSelectorEl.querySelectorAll('input[name="unit"]').forEach((radio) => {
        radio.addEventListener("change", () => {
          if (!feedbackEl.hidden) {
            clearFeedback();
          }
        });
      });
    }

    if (draftBannerEl) {
      const showingDraft = activeSource === "draft" || activeSource === "published_pending";
      draftBannerEl.hidden = !showingDraft;
      if (showingDraft) {
        if (draftBannerTitleEl) {
          draftBannerTitleEl.textContent =
            activeSource === "published_pending"
              ? "Đang chờ GitHub Pages đồng bộ:"
              : "Chế độ xem trước bản nháp cục bộ:";
        }
        if (draftBannerDescEl) {
          draftBannerDescEl.textContent =
            activeSource === "published_pending"
              ? "Đang hiển thị bản vừa xuất bản lên GitHub (chờ GitHub Pages đồng bộ trong ~1–2 phút)."
              : "Đang hiển thị bản nháp vừa chỉnh sửa tại trang Quản trị (chỉ thấy trên trình duyệt này cho đến khi xuất bản).";
        }
      }
    }
  }

  function getSelectedUnit() {
    const checked = form.querySelector('input[name="unit"]:checked');
    return checked ? checked.value : "";
  }

  function selectUnit(unitKey) {
    const radios = form.querySelectorAll('input[name="unit"]');
    for (const radio of radios) {
      if (radio.value === unitKey) {
        radio.checked = true;
        return;
      }
    }
  }

  function clearFeedback() {
    feedbackEl.hidden = true;
    feedbackEl.className = "form-feedback";
    feedbackEl.innerHTML = "";
  }

  function showFeedback(type, html) {
    feedbackEl.className = `form-feedback is-${type}`;
    feedbackEl.innerHTML = html;
    feedbackEl.hidden = false;
  }

  function hideMatches() {
    matchesPanel.hidden = true;
    matchesPanel.innerHTML = "";
  }

  function hideResult() {
    resultPanel.hidden = true;
    resultPanel.innerHTML = "";
  }

  function getStudentVariants(student) {
    const names = [student.name];
    if (Array.isArray(student.aliases)) {
      names.push(...student.aliases);
    }
    return names;
  }

  function findMatchesInUnit(unitKey, rawQuery) {
    const unit = hasOwnUnit(unitKey) ? DATA.units[unitKey] : null;
    if (!unit) return { exact: [], partial: [] };

    const qStrict = normalizeStrict(rawQuery);
    const qNorm = normalizeText(rawQuery);
    if (!qNorm) return { exact: [], partial: [] };

    const exactStrict = [];
    const exactNorm = [];
    const partial = [];
    const tokens = qNorm.split(" ").filter(Boolean);

    for (const student of unit.students) {
      const variants = getStudentVariants(student);

      if (variants.some((v) => normalizeStrict(v) === qStrict)) {
        exactStrict.push(student);
        continue;
      }

      if (variants.some((v) => normalizeText(v) === qNorm)) {
        exactNorm.push(student);
        continue;
      }

      const matchedPartial = variants.some((v) => {
        const vNorm = normalizeText(v);
        if (vNorm.includes(qNorm)) return true;
        return tokens.length > 0 && tokens.every((t) => vNorm.includes(t));
      });

      if (matchedPartial) {
        partial.push(student);
      }
    }

    if (exactStrict.length > 0) {
      return { exact: exactStrict, partial: [] };
    }
    if (exactNorm.length > 0) {
      return { exact: exactNorm, partial: [] };
    }
    return { exact: [], partial };
  }

  function findHintInOtherUnits(excludedUnit, rawQuery) {
    for (const unitKey of Object.keys(DATA.units)) {
      if (unitKey === excludedUnit) continue;
      const res = findMatchesInUnit(unitKey, rawQuery);
      if (res.exact.length > 0) {
        return { unitKey, count: res.exact.length, exact: true };
      }
    }
    for (const unitKey of Object.keys(DATA.units)) {
      if (unitKey === excludedUnit) continue;
      const res = findMatchesInUnit(unitKey, rawQuery);
      if (res.partial.length === 1) {
        return { unitKey, count: 1, exact: false };
      }
    }
    return null;
  }

  function computeTranscriptStats(unit, student) {
    let earnedCreditsMilli = 0;
    let totalWeightedCreditsMilli = 0;
    let scoredCount = 0;
    let hasUnweightedSubject = false;
    let hasMissingWeighted = false;
    let maxItem = null;
    let minItem = null;

    unit.primarySubjects.forEach((subj, idx) => {
      const score = student.primary[idx];
      const hasCredit = subj.credit !== null && subj.credit !== undefined && Number(subj.credit) > 0;
      if (hasCredit) {
        totalWeightedCreditsMilli += Math.round(Number(subj.credit) * 1000);
      } else {
        hasUnweightedSubject = true;
      }

      if (score !== null && score !== undefined) {
        scoredCount += 1;
        if (hasCredit) {
          earnedCreditsMilli += Math.round(Number(subj.credit) * 1000);
        }
        if (!maxItem || score > maxItem.score) {
          maxItem = { code: subj.code, score };
        }
        if (!minItem || score < minItem.score) {
          minItem = { code: subj.code, score };
        }
      } else if (hasCredit) {
        hasMissingWeighted = true;
      }
    });

    return {
      earnedCredits: earnedCreditsMilli / 1000,
      totalWeightedCredits: totalWeightedCreditsMilli / 1000,
      scoredCount,
      totalSubjects: unit.primarySubjects.length,
      hasUnweightedSubject,
      hasMissingWeighted,
      maxItem,
      minItem,
    };
  }

  function renderDisambiguation(unitKey, students) {
    hideResult();
    const unit = DATA.units[unitKey];
    const nameCounts = new Map();
    students.forEach((s) => {
      const k = normalizeStrict(s.name);
      nameCounts.set(k, (nameCounts.get(k) || 0) + 1);
    });

    const chipsHtml = students
      .map((s, idx) => {
        const isDupName = (nameCounts.get(normalizeStrict(s.name)) || 0) > 1;
        let label = s.name;
        if (isDupName) {
          const stt = unit ? unit.students.indexOf(s) + 1 : idx + 1;
          const aliasNote = Array.isArray(s.aliases) && s.aliases.length > 0 ? ` · ${s.aliases[0]}` : "";
          label = `${s.name} (STT #${stt}${aliasNote})`;
        }
        return `<button type="button" class="match-chip" data-match-index="${idx}">${escapeHtml(label)}</button>`;
      })
      .join("");

    matchesPanel.innerHTML = `
      <p class="matches-title">Tìm thấy ${students.length} học viên khớp từ khóa tại đơn vị <strong>${escapeHtml(unit ? unit.label : unitKey)}</strong>. Vui lòng chọn đúng họ và tên của bạn:</p>
      <div class="match-list">${chipsHtml}</div>
    `;
    matchesPanel.hidden = false;

    matchesPanel.querySelectorAll(".match-chip").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.getAttribute("data-match-index"));
        const chosen = students[idx];
        if (chosen) {
          nameInput.value = chosen.name;
          updateClearBtn();
          hideMatches();
          renderTranscript(unitKey, chosen);
        }
      });
    });

    matchesPanel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  function renderTranscript(unitKey, student) {
    clearFeedback();
    hideMatches();

    const unit = DATA.units[unitKey];
    const effectiveGpa =
      student.gpa !== undefined
        ? student.gpa
        : Core
        ? Core.calculateStudentGpa(unit.primarySubjects, student.primary)
        : null;
    const gpaTier = getTier(effectiveGpa);
    const stats = computeTranscriptStats(unit, student);

    const primaryRowsHtml =
      unit.primarySubjects.length === 0
        ? `<tr><td colspan="5" style="text-align:center;color:var(--text-muted);padding:20px;">Đơn vị chưa có học phần chính nào.</td></tr>`
        : unit.primarySubjects
            .map((subj, idx) => {
              const score = student.primary[idx];
              const hasScore = score !== null && score !== undefined;
              const hasCredit = subj.credit !== null && subj.credit !== undefined && Number(subj.credit) > 0;
              const scoreTier = getTier(score);
              const barWidth = hasScore ? Math.max(0, Math.min(100, score * 10)) : 0;

              let statusHtml = "";
              if (!hasScore) {
                statusHtml = `<span class="status-tag tier-neutral">Chưa cập nhật</span>`;
              } else if (!hasCredit) {
                statusHtml = `
                  <div class="score-visual">
                    <div class="mini-bar" aria-hidden="true">
                      <div class="mini-bar-fill tier-neutral" style="width:${barWidth}%"></div>
                    </div>
                    <span class="status-tag tier-neutral">Chưa tính ĐTB</span>
                  </div>
                `;
              } else {
                statusHtml = `
                  <div class="score-visual">
                    <div class="mini-bar" aria-hidden="true">
                      <div class="mini-bar-fill tier-${scoreTier.key}" style="width:${barWidth}%"></div>
                    </div>
                    <span class="status-tag tier-${scoreTier.key}">${escapeHtml(scoreTier.label)}</span>
                  </div>
                `;
              }

              return `
                <tr>
                  <td class="col-stt">${idx + 1}</td>
                  <td><span class="subject-code">${escapeHtml(subj.code)}</span></td>
                  <td class="col-credit">
                    ${hasCredit ? `<span class="credit-num">${escapeHtml(formatCredit(subj.credit))}</span>` : `<span class="credit-none">Chưa gắn</span>`}
                  </td>
                  <td class="col-score">
                    ${hasScore ? `<span class="score-num">${escapeHtml(formatScore(score))}</span>` : `<span class="score-empty">Chưa có điểm</span>`}
                  </td>
                  <td class="col-status">${statusHtml}</td>
                </tr>
              `;
            })
            .join("");

    const secondarySectionHtml =
      unit.secondarySubjects.length === 0
        ? ""
        : (() => {
            const secondaryItemsHtml = unit.secondarySubjects
              .map((code, idx) => {
                const score = student.secondary[idx];
                const hasScore = score !== null && score !== undefined;
                const scoreTier = getTier(score);
                const barWidth = hasScore ? Math.max(0, Math.min(100, score * 10)) : 0;

                return `
                  <div class="secondary-item">
                    <div class="secondary-item-top">
                      <span class="subject-code">${escapeHtml(code)}</span>
                      ${hasScore ? `<span class="score-num">${escapeHtml(formatScore(score))}</span>` : `<span class="score-empty">—</span>`}
                    </div>
                    <div class="mini-bar" style="max-width:none" aria-hidden="true">
                      <div class="mini-bar-fill tier-${scoreTier.key}" style="width:${barWidth}%"></div>
                    </div>
                  </div>
                `;
              })
              .join("");

            return `
              <div class="secondary-section">
                <button
                  type="button"
                  class="accordion-trigger"
                  id="secondary-toggle"
                  aria-expanded="false"
                  aria-controls="secondary-body"
                >
                  <span class="accordion-title-group">
                    <span class="accordion-title">Xem thêm bảng điểm nhóm cột C–H (${unit.secondarySubjects.length} môn)</span>
                    <span class="accordion-badge">Tham khảo · Không tính vào ĐTB</span>
                  </span>
                  <svg class="accordion-chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <polyline points="6 9 12 15 18 9" />
                  </svg>
                </button>
                <div id="secondary-body" class="accordion-content" hidden>
                  <div class="secondary-grid">
                    ${secondaryItemsHtml}
                  </div>
                  <p class="secondary-note">Các cột điểm này nằm ở nhóm cột nền vàng (C–H) trong file bảng điểm gốc và không tham gia phép tính Điểm TB ở cột Z.</p>
                </div>
              </div>
            `;
          })();

    const unweightedCodes = unit.primarySubjects
      .filter((s) => s.credit === null || s.credit === undefined || Number(s.credit) <= 0)
      .map((s) => s.code);

    const creditDisplay =
      stats.earnedCredits === stats.totalWeightedCredits
        ? `${formatCredit(stats.earnedCredits) || "0"}`
        : `${formatCredit(stats.earnedCredits) || "0"} / ${formatCredit(stats.totalWeightedCredits) || "0"}`;

    const creditNote =
      stats.totalWeightedCredits === 0
        ? "Chưa có môn nào gắn hệ số"
        : stats.earnedCredits === stats.totalWeightedCredits
        ? "Đủ tất cả môn có hệ số"
        : "Trừ học phần chưa có điểm";

    const rangeDisplay =
      stats.maxItem && stats.minItem
        ? `${formatScore(stats.maxItem.score)} · ${formatScore(stats.minItem.score)}`
        : "—";

    const rangeNote =
      stats.maxItem && stats.minItem
        ? `Cao nhất: ${stats.maxItem.code} · Thấp nhất: ${stats.minItem.code}`
        : "";

    const notes = [
      `<p>• Công thức: <strong>Điểm TB = Tổng (Điểm × Hệ số) / Tổng hệ số các môn đã có điểm</strong> (làm tròn 2 chữ số thập phân).</p>`,
    ];
    if (unweightedCodes.length > 0) {
      notes.push(
        `<p>• Lưu ý: Học phần <strong>${escapeHtml(unweightedCodes.join(", "))}</strong> tại đơn vị <strong>${escapeHtml(unitKey)}</strong> chưa gắn hệ số nên chỉ hiển thị tham khảo, chưa tính vào Điểm TB.</p>`
      );
    }
    if (stats.hasMissingWeighted) {
      notes.push(
        `<p>• Học phần chưa có điểm sẽ tự động bỏ qua khỏi tổng hệ số khi tính Điểm TB hiện tại.</p>`
      );
    }

    resultPanel.innerHTML = `
      <article class="card transcript-card">
        <div class="student-banner">
          <div class="student-meta">
            <span class="unit-tag">${escapeHtml(formatUnitDisplay(unit, unitKey))} · ${escapeHtml(DATA.meta.classUnit)} · ${escapeHtml(DATA.meta.year)}</span>
            <h2 class="student-fullname">${escapeHtml(student.name)}</h2>
            <span class="tier-badge tier-${gpaTier.key}">Xếp loại hiện tại: ${escapeHtml(gpaTier.label)}</span>
          </div>

          <div class="gpa-hero" aria-label="Điểm trung bình hiện tại">
            <span class="gpa-label">Điểm TB hiện tại</span>
            <span class="gpa-value">${escapeHtml(formatGpa(effectiveGpa))}</span>
            <span class="gpa-sub">Thang điểm 10</span>
          </div>
        </div>

        <div class="kpi-strip">
          <div class="kpi-item">
            <div class="kpi-label">Tổng hệ số tính ĐTB</div>
            <div class="kpi-value">${escapeHtml(creditDisplay)}</div>
            <div class="kpi-note">${escapeHtml(creditNote)}</div>
          </div>
          <div class="kpi-item">
            <div class="kpi-label">Số môn đã có điểm</div>
            <div class="kpi-value">${stats.scoredCount} / ${stats.totalSubjects}</div>
            <div class="kpi-note">Trong bảng điểm học phần chính</div>
          </div>
          <div class="kpi-item">
            <div class="kpi-label">Cao nhất / Thấp nhất</div>
            <div class="kpi-value">${escapeHtml(rangeDisplay)}</div>
            <div class="kpi-note">${escapeHtml(rangeNote)}</div>
          </div>
        </div>

        <div class="section-block">
          <div class="section-header">
            <h3>Bảng điểm học phần (tính Điểm TB)</h3>
            <span class="section-pill">Nhóm cột R–Y · ${stats.totalSubjects} học phần</span>
          </div>

          <div class="table-scroll">
            <table class="grade-table">
              <thead>
                <tr>
                  <th class="col-stt">STT</th>
                  <th>Mã học phần</th>
                  <th class="col-credit">Hệ số</th>
                  <th class="col-score">Điểm</th>
                  <th class="col-status">Đánh giá</th>
                </tr>
              </thead>
              <tbody>
                ${primaryRowsHtml}
              </tbody>
              <tfoot>
                <tr>
                  <td colspan="2">Điểm trung bình hiện tại</td>
                  <td class="col-credit"><span class="credit-num">${escapeHtml(formatCredit(stats.earnedCredits) || "0")}</span></td>
                  <td class="col-score"><span class="score-num">${escapeHtml(formatGpa(effectiveGpa))}</span></td>
                  <td><span class="status-tag tier-${gpaTier.key}">${escapeHtml(gpaTier.label)}</span></td>
                </tr>
              </tfoot>
            </table>
          </div>

          <div class="table-notes">
            ${notes.join("")}
          </div>
        </div>

        ${secondarySectionHtml}

        <div class="result-actions">
          <button type="button" class="btn btn-secondary" id="print-btn">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <polyline points="6 9 6 2 18 2 18 9" />
              <path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" />
              <rect x="6" y="14" width="12" height="8" />
            </svg>
            <span>In / Lưu PDF</span>
          </button>
          <button type="button" class="btn btn-ghost" id="reset-btn">
            <span>Tra cứu học viên khác</span>
          </button>
        </div>
      </article>
    `;

    resultPanel.hidden = false;

    const toggleBtn = document.getElementById("secondary-toggle");
    const secondaryBody = document.getElementById("secondary-body");
    if (toggleBtn && secondaryBody) {
      toggleBtn.addEventListener("click", () => {
        const expanded = toggleBtn.getAttribute("aria-expanded") === "true";
        toggleBtn.setAttribute("aria-expanded", String(!expanded));
        secondaryBody.hidden = expanded;
      });
    }

    document.getElementById("print-btn").addEventListener("click", () => {
      window.print();
    });

    document.getElementById("reset-btn").addEventListener("click", () => {
      hideResult();
      hideMatches();
      clearFeedback();
      nameInput.value = "";
      updateClearBtn();
      nameInput.focus();
      window.scrollTo({ top: 0, behavior: "smooth" });
    });

    resultPanel.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function handleSearch(unitKey, rawName) {
    clearFeedback();
    hideMatches();

    if (!unitKey || !hasOwnUnit(unitKey)) {
      hideResult();
      const labels = Object.keys(DATA.units)
        .map((k) => `<strong>${escapeHtml(DATA.units[k].label || k)}</strong>`)
        .join(", ");
      showFeedback("error", `<span>Vui lòng chọn đơn vị (${labels}) trước khi tra cứu.</span>`);
      return;
    }

    const trimmed = rawName.trim();
    if (!trimmed) {
      hideResult();
      showFeedback("error", "<span>Vui lòng nhập <strong>họ và tên</strong> của bạn để tra cứu điểm.</span>");
      nameInput.focus();
      return;
    }

    const { exact, partial } = findMatchesInUnit(unitKey, trimmed);

    if (exact.length === 1) {
      renderTranscript(unitKey, exact[0]);
      return;
    }

    if (exact.length > 1) {
      renderDisambiguation(unitKey, exact);
      return;
    }

    if (partial.length === 1) {
      renderTranscript(unitKey, partial[0]);
      return;
    }

    if (partial.length > 1) {
      renderDisambiguation(unitKey, partial);
      return;
    }

    hideResult();
    const otherHint = findHintInOtherUnits(unitKey, trimmed);
    if (otherHint) {
      showFeedback(
        "info",
        `<span>Không tìm thấy <strong>"${escapeHtml(trimmed)}"</strong> tại đơn vị <strong>${escapeHtml(unitKey)}</strong>. Tìm thấy tên khớp ở đơn vị <strong>${escapeHtml(otherHint.unitKey)}</strong>.</span>
         <button type="button" class="switch-unit-btn" id="switch-unit-btn">Chuyển sang ${escapeHtml(otherHint.unitKey)} &amp; tra cứu</button>`
      );
      const switchBtn = document.getElementById("switch-unit-btn");
      if (switchBtn) {
        switchBtn.addEventListener("click", () => {
          selectUnit(otherHint.unitKey);
          handleSearch(otherHint.unitKey, trimmed);
        });
      }
      return;
    }

    showFeedback(
      "error",
      `<span>Không tìm thấy học viên <strong>"${escapeHtml(trimmed)}"</strong> tại đơn vị <strong>${escapeHtml(unitKey)}</strong>. Vui lòng kiểm tra lại chính tả họ tên hoặc chọn đúng đơn vị.</span>`
    );
  }

  function updateClearBtn() {
    clearInputBtn.hidden = nameInput.value.length === 0;
  }

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    handleSearch(getSelectedUnit(), nameInput.value);
  });

  nameInput.addEventListener("input", () => {
    updateClearBtn();
    if (!feedbackEl.hidden) {
      clearFeedback();
    }
  });

  clearInputBtn.addEventListener("click", () => {
    nameInput.value = "";
    updateClearBtn();
    clearFeedback();
    hideMatches();
    nameInput.focus();
  });

  if (viewPublishedBtn) {
    viewPublishedBtn.addEventListener("click", () => {
      forceFileData = true;
      loadData();
      hideResult();
      hideMatches();
      clearFeedback();
    });
  }

  window.addEventListener("storage", (event) => {
    if (Core && (event.key === Core.DRAFT_STORAGE_KEY || event.key === null) && !forceFileData) {
      loadData();
      if (!resultPanel.hidden) {
        const selected = getSelectedUnit();
        if (selected && hasOwnUnit(selected) && nameInput.value.trim()) {
          handleSearch(selected, nameInput.value);
        } else {
          hideResult();
          hideMatches();
        }
      }
    }
  });

  loadData();
})();