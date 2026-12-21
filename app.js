(function () {
  "use strict";

  const DATA = window.GRADE_DATA;
  if (!DATA || !DATA.units) {
    console.error("Không thể tải dữ liệu điểm học phần.");
    return;
  }

  const form = document.getElementById("lookup-form");
  const nameInput = document.getElementById("student-name");
  const clearInputBtn = document.getElementById("clear-input-btn");
  const feedbackEl = document.getElementById("form-feedback");
  const matchesPanel = document.getElementById("matches-panel");
  const resultPanel = document.getElementById("result-panel");

  /**
   * Chuẩn hóa chuỗi tiếng Việt để so khớp linh hoạt:
   * - Đưa về dạng NFC
   * - Bỏ dấu thanh & chuyển đ -> d
   * - Thay dấu chấm, gạch ngang bằng khoảng trắng và gộp khoảng trắng thừa
   */
  function normalizeText(str) {
    return String(str || "")
      .normalize("NFC")
      .toLowerCase()
      .replace(/đ/g, "d")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[.,\-_/]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function normalizeStrict(str) {
    return String(str || "")
      .normalize("NFC")
      .toLowerCase()
      .replace(/[.,]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatScore(val) {
    if (val === null || val === undefined) return null;
    return Number(val).toFixed(1);
  }

  function formatGpa(val) {
    if (val === null || val === undefined) return "—";
    return Number(val).toFixed(2);
  }

  function getTier(score) {
    if (score === null || score === undefined) {
      return { key: "neutral", label: "Chưa có điểm" };
    }
    if (score < 5.0) {
      return { key: "fail", label: "Không đạt" };
    }
    if (score < 7.0) {
      return { key: "pass", label: "Đạt" };
    }
    if (score < 8.0) {
      return { key: "good", label: "Khá" };
    }
    return { key: "excellent", label: "Giỏi" };
  }

  function getSelectedUnit() {
    const checked = form.querySelector('input[name="unit"]:checked');
    return checked ? checked.value : "";
  }

  function selectUnit(unitKey) {
    const radio = form.querySelector(`input[name="unit"][value="${unitKey}"]`);
    if (radio) {
      radio.checked = true;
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
    const unit = DATA.units[unitKey];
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
    let earnedCredits = 0;
    let totalWeightedCredits = 0;
    let scoredCount = 0;
    let hasUnweightedSubject = false;
    let hasMissingWeighted = false;
    let maxItem = null;
    let minItem = null;

    unit.primarySubjects.forEach((subj, idx) => {
      const score = student.primary[idx];
      if (subj.credit !== null) {
        totalWeightedCredits += subj.credit;
      } else {
        hasUnweightedSubject = true;
      }

      if (score !== null && score !== undefined) {
        scoredCount += 1;
        if (subj.credit !== null) {
          earnedCredits += subj.credit;
        }
        if (!maxItem || score > maxItem.score) {
          maxItem = { code: subj.code, score };
        }
        if (!minItem || score < minItem.score) {
          minItem = { code: subj.code, score };
        }
      } else if (subj.credit !== null) {
        hasMissingWeighted = true;
      }
    });

    return {
      earnedCredits,
      totalWeightedCredits,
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
    const chipsHtml = students
      .map(
        (s, idx) =>
          `<button type="button" class="match-chip" data-match-index="${idx}">${escapeHtml(s.name)}</button>`
      )
      .join("");

    matchesPanel.innerHTML = `
      <p class="matches-title">Tìm thấy ${students.length} học viên khớp từ khóa tại đơn vị <strong>${escapeHtml(unitKey)}</strong>. Vui lòng chọn đúng họ và tên của bạn:</p>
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
    const gpaTier = getTier(student.gpa);
    const stats = computeTranscriptStats(unit, student);

    const primaryRowsHtml = unit.primarySubjects
      .map((subj, idx) => {
        const score = student.primary[idx];
        const hasScore = score !== null && score !== undefined;
        const hasCredit = subj.credit !== null && subj.credit !== undefined;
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
              ${hasCredit ? `<span class="credit-num">${subj.credit}</span>` : `<span class="credit-none">Chưa gắn</span>`}
            </td>
            <td class="col-score">
              ${hasScore ? `<span class="score-num">${formatScore(score)}</span>` : `<span class="score-empty">Chưa có điểm</span>`}
            </td>
            <td class="col-status">${statusHtml}</td>
          </tr>
        `;
      })
      .join("");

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
              ${hasScore ? `<span class="score-num">${formatScore(score)}</span>` : `<span class="score-empty">—</span>`}
            </div>
            <div class="mini-bar" style="max-width:none" aria-hidden="true">
              <div class="mini-bar-fill tier-${scoreTier.key}" style="width:${barWidth}%"></div>
            </div>
          </div>
        `;
      })
      .join("");

    const unweightedCodes = unit.primarySubjects
      .filter((s) => s.credit === null)
      .map((s) => s.code);

    const creditDisplay =
      stats.earnedCredits === stats.totalWeightedCredits
        ? `${stats.earnedCredits}`
        : `${stats.earnedCredits} / ${stats.totalWeightedCredits}`;

    const creditNote =
      stats.earnedCredits === stats.totalWeightedCredits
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
            <span class="unit-tag">Đơn vị ${escapeHtml(unit.label)} · ${escapeHtml(DATA.meta.classUnit)} · ${escapeHtml(DATA.meta.year)}</span>
            <h2 class="student-fullname">${escapeHtml(student.name)}</h2>
            <span class="tier-badge tier-${gpaTier.key}">Xếp loại hiện tại: ${escapeHtml(gpaTier.label)}</span>
          </div>

          <div class="gpa-hero" aria-label="Điểm trung bình hiện tại">
            <span class="gpa-label">Điểm TB hiện tại</span>
            <span class="gpa-value">${formatGpa(student.gpa)}</span>
            <span class="gpa-sub">Thang điểm 10</span>
          </div>
        </div>

        <div class="kpi-strip">
          <div class="kpi-item">
            <div class="kpi-label">Tổng hệ số tính ĐTB</div>
            <div class="kpi-value">${creditDisplay}</div>
            <div class="kpi-note">${escapeHtml(creditNote)}</div>
          </div>
          <div class="kpi-item">
            <div class="kpi-label">Số môn đã có điểm</div>
            <div class="kpi-value">${stats.scoredCount} / ${stats.totalSubjects}</div>
            <div class="kpi-note">Trong bảng điểm học phần chính</div>
          </div>
          <div class="kpi-item">
            <div class="kpi-label">Cao nhất / Thấp nhất</div>
            <div class="kpi-value">${rangeDisplay}</div>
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
                  <td class="col-credit"><span class="credit-num">${stats.earnedCredits}</span></td>
                  <td class="col-score"><span class="score-num">${formatGpa(student.gpa)}</span></td>
                  <td><span class="status-tag tier-${gpaTier.key}">${escapeHtml(gpaTier.label)}</span></td>
                </tr>
              </tfoot>
            </table>
          </div>

          <div class="table-notes">
            ${notes.join("")}
          </div>
        </div>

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
    toggleBtn.addEventListener("click", () => {
      const expanded = toggleBtn.getAttribute("aria-expanded") === "true";
      toggleBtn.setAttribute("aria-expanded", String(!expanded));
      secondaryBody.hidden = expanded;
    });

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

    if (!unitKey) {
      hideResult();
      showFeedback("error", "<span>Vui lòng chọn đơn vị (<strong>b7</strong>, <strong>b8</strong> hoặc <strong>b9</strong>) trước khi tra cứu.</span>");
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

    // Không tìm thấy ở đơn vị đang chọn -> kiểm tra gợi ý đơn vị khác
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

  form.querySelectorAll('input[name="unit"]').forEach((radio) => {
    radio.addEventListener("change", () => {
      if (!feedbackEl.hidden) {
        clearFeedback();
      }
    });
  });
})();
