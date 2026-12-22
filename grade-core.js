// Core engine cho Cổng tra cứu & Quản trị điểm học phần — Đại đội c27
// Dùng chung giữa trang tra cứu (index.html), trang quản trị (admin.html) và bộ kiểm thử Node.js.
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.GradeCore = factory();
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const DRAFT_STORAGE_KEY = "c27_diem_hp_draft_v1";
  const GITHUB_CONFIG_KEY = "c27_diem_hp_gh_cfg_v1";
  const GITHUB_TOKEN_SESSION_KEY = "c27_diem_hp_gh_token_session_v1";
  const GITHUB_TOKEN_LOCAL_KEY = "c27_diem_hp_gh_token_local_v1";

  const DEFAULT_GITHUB_CONFIG = Object.freeze({
    owner: "dungsamaa",
    repo: "diem-hp",
    branch: "main",
    path: "data.js",
  });

  const FORBIDDEN_UNIT_KEYS = new Set([
    "__proto__",
    "prototype",
    "constructor",
    "tostring",
    "valueof",
    "hasownproperty",
    "isprototypeof",
    "propertyisenumerable",
    "tolocalestring",
    "__definegetter__",
    "__definesetter__",
    "__lookupgetter__",
    "__lookupsetter__",
  ]);

  function hasOwn(obj, key) {
    return Boolean(obj) && Object.prototype.hasOwnProperty.call(obj, key);
  }

  function isValidUnitKey(key) {
    if (typeof key !== "string") return false;
    if (!/^[a-zA-Z0-9_-]{1,20}$/.test(key)) return false;
    return !FORBIDDEN_UNIT_KEYS.has(key.toLowerCase());
  }

  function sanitizeSingleLine(str) {
    return String(str === null || str === undefined ? "" : str)
      .replace(/[\r\n\u2028\u2029]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function escapeHtml(str) {
    return String(str === null || str === undefined ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  /**
   * Chuẩn hóa chuỗi tiếng Việt để so khớp không dấu linh hoạt.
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

  function cloneData(data) {
    return JSON.parse(JSON.stringify(data));
  }

  function roundHalfUpDecimalString(decimalStr, decimals) {
    const clean = String(decimalStr).trim();
    const neg = clean.startsWith("-");
    const unsigned = neg ? clean.slice(1) : clean;
    const parts = unsigned.split(".");
    const intPart = (parts[0] || "0").replace(/^0+(?=\d)/, "") || "0";
    const fracPart = parts[1] || "";

    if (fracPart.length <= decimals) {
      const val = Number(fracPart ? `${intPart}.${fracPart}` : intPart);
      return neg && val !== 0 ? -val : val;
    }

    const keptFrac = fracPart.slice(0, decimals);
    const nextDigit = fracPart.charCodeAt(decimals) - 48;
    const factor = Math.pow(10, decimals);
    let result;
    if (typeof BigInt === "function") {
      let scaled = BigInt(intPart + keptFrac);
      if (nextDigit >= 5) {
        scaled += BigInt(1);
      }
      result = Number(scaled) / factor;
    } else {
      let scaled = Number(intPart + keptFrac);
      if (nextDigit >= 5) {
        scaled += 1;
      }
      result = scaled / factor;
    }
    return neg && result !== 0 ? -result : result;
  }

  function roundTo(val, decimals) {
    const num = Number(val);
    if (!Number.isFinite(num)) return NaN;
    if (num === 0) return 0;
    const prec = num.toPrecision(15);
    if (/[eE]/.test(prec)) {
      const fixed = num.toFixed(Math.min(20, decimals + 8));
      return roundHalfUpDecimalString(fixed, decimals);
    }
    return roundHalfUpDecimalString(prec, decimals);
  }

  function formatScore(val) {
    if (val === null || val === undefined || val === "") return null;
    const num = Number(val);
    if (!Number.isFinite(num)) return null;
    const rounded = roundTo(num, 2);
    const hundredths = Math.round(rounded * 100);
    if (hundredths % 10 === 0) {
      return (hundredths / 100).toFixed(1);
    }
    return (hundredths / 100).toFixed(2);
  }

  function formatCredit(val) {
    if (val === null || val === undefined || val === "") return "";
    const num = Number(val);
    if (!Number.isFinite(num)) return "";
    return String(roundTo(num, 3));
  }

  function formatGpa(val) {
    if (val === null || val === undefined || val === "") return "—";
    const num = Number(val);
    if (!Number.isFinite(num)) return "—";
    return num.toFixed(2);
  }

  function getTier(score) {
    if (score === null || score === undefined || !Number.isFinite(Number(score))) {
      return { key: "neutral", label: "Chưa có điểm" };
    }
    const num = Number(score);
    if (num < 5.0) {
      return { key: "fail", label: "Không đạt" };
    }
    if (num < 7.0) {
      return { key: "pass", label: "Đạt" };
    }
    if (num < 8.0) {
      return { key: "good", label: "Khá" };
    }
    return { key: "excellent", label: "Giỏi" };
  }

  function parseScore(raw) {
    if (raw === null || raw === undefined) {
      return { ok: true, value: null };
    }
    if (typeof raw === "number") {
      if (!Number.isFinite(raw) || raw < 0 || raw > 10) {
        return { ok: false, error: "Điểm phải nằm trong khoảng từ 0 đến 10." };
      }
      return { ok: true, value: roundTo(raw, 2) };
    }
    if (typeof raw !== "string") {
      return { ok: false, error: "Giá trị điểm không đúng kiểu dữ liệu (chỉ nhận số từ 0 đến 10)." };
    }
    const str = raw.trim();
    if (!str || str === "-" || str === "—" || str === "–") {
      return { ok: true, value: null };
    }
    const normalized = str.replace(/,/g, ".");
    if (!/^\d+(?:\.\d+)?$/.test(normalized)) {
      return { ok: false, error: `Giá trị điểm "${str}" không hợp lệ (chỉ nhập số từ 0 đến 10).` };
    }
    const num = Number(normalized);
    if (!Number.isFinite(num) || num < 0 || num > 10) {
      return { ok: false, error: `Điểm "${str}" phải nằm trong khoảng từ 0 đến 10.` };
    }
    return { ok: true, value: roundHalfUpDecimalString(normalized, 2) };
  }

  function parseCredit(raw) {
    if (raw === null || raw === undefined) {
      return { ok: true, value: null };
    }
    if (typeof raw === "number") {
      if (!Number.isFinite(raw) || raw <= 0 || raw > 50) {
        return { ok: false, error: "Hệ số phải lớn hơn 0 và không vượt quá 50 (hoặc để trống nếu chưa gắn)." };
      }
      const rounded = roundTo(raw, 3);
      if (rounded <= 0 || rounded > 50) {
        return { ok: false, error: "Hệ số phải lớn hơn 0 (tối thiểu 0.001) và không vượt quá 50." };
      }
      return { ok: true, value: rounded };
    }
    if (typeof raw !== "string") {
      return { ok: false, error: "Giá trị hệ số không đúng kiểu dữ liệu." };
    }
    const str = raw.trim();
    if (!str || str === "-" || str === "—" || str === "–") {
      return { ok: true, value: null };
    }
    const normalized = str.replace(/,/g, ".");
    if (!/^\d+(?:\.\d+)?$/.test(normalized)) {
      return { ok: false, error: `Hệ số "${str}" không hợp lệ (nhập số dương hoặc để trống).` };
    }
    const num = Number(normalized);
    if (!Number.isFinite(num) || num <= 0 || num > 50) {
      return { ok: false, error: `Hệ số "${str}" phải lớn hơn 0 và không vượt quá 50.` };
    }
    const rounded = roundHalfUpDecimalString(normalized, 3);
    if (rounded <= 0 || rounded > 50) {
      return { ok: false, error: `Hệ số "${str}" phải lớn hơn 0 (tối thiểu 0.001) và không vượt quá 50.` };
    }
    return { ok: true, value: rounded };
  }

  /**
   * Tính Điểm TB với số học nguyên chính xác (BigInt), làm tròn half-up 2 chữ số thập phân
   * khớp 100% với công thức ROUND(..., 2) của Excel (tránh sai số IEEE-754 như 7.974999999999999).
   */
  function calculateStudentGpa(primarySubjects, primaryScores) {
    if (!Array.isArray(primarySubjects) || !Array.isArray(primaryScores)) {
      return null;
    }

    if (typeof BigInt === "function") {
      let num = BigInt(0);
      let den = BigInt(0);

      for (let i = 0; i < primarySubjects.length; i += 1) {
        const subj = primarySubjects[i];
        const sc = primaryScores[i];
        if (!subj || subj.credit === null || subj.credit === undefined) continue;
        const creditNum = Number(subj.credit);
        if (!Number.isFinite(creditNum) || creditNum <= 0) continue;
        if (sc === null || sc === undefined) continue;
        const scoreNum = Number(sc);
        if (!Number.isFinite(scoreNum) || scoreNum < 0) continue;

        const scInt = BigInt(Math.round(scoreNum * 1000));
        const crInt = BigInt(Math.round(creditNum * 1000));
        num += scInt * crInt;
        den += crInt;
      }

      if (den <= BigInt(0)) return null;
      const denomScaled = den * BigInt(10);
      let q = num / denomScaled;
      const r = num % denomScaled;
      if (r * BigInt(2) >= denomScaled) {
        q += BigInt(1);
      }
      return Number(q) / 100;
    }

    let numF = 0;
    let denF = 0;
    for (let i = 0; i < primarySubjects.length; i += 1) {
      const subj = primarySubjects[i];
      const sc = primaryScores[i];
      if (!subj || subj.credit === null || subj.credit === undefined || subj.credit <= 0) continue;
      if (sc === null || sc === undefined) continue;
      numF += Number(sc) * Number(subj.credit);
      denF += Number(subj.credit);
    }
    if (denF <= 0) return null;
    return Math.round((numF / denF + 1e-12) * 100) / 100;
  }

  function calculateUnitTotalCredits(primarySubjects) {
    if (!Array.isArray(primarySubjects)) return 0;
    let sumMilli = 0;
    for (const subj of primarySubjects) {
      if (subj && subj.credit !== null && subj.credit !== undefined) {
        const num = Number(subj.credit);
        if (Number.isFinite(num) && num > 0) {
          sumMilli += Math.round(num * 1000);
        }
      }
    }
    return sumMilli / 1000;
  }

  function normalizeAliases(aliases) {
    if (!aliases) return [];
    const list = Array.isArray(aliases)
      ? aliases
      : String(aliases)
          .split(/[\n,;]+/)
          .map((s) => s.trim());
    const seen = new Set();
    const out = [];
    for (const item of list) {
      const clean = String(item || "").trim();
      if (!clean) continue;
      const key = normalizeStrict(clean);
      if (!seen.has(key)) {
        seen.add(key);
        out.push(clean);
      }
    }
    return out;
  }

  function alignScoreArray(arr, targetLen) {
    const out = new Array(targetLen).fill(null);
    if (!Array.isArray(arr)) return out;
    for (let i = 0; i < Math.min(arr.length, targetLen); i += 1) {
      const parsed = parseScore(arr[i]);
      out[i] = parsed.ok ? parsed.value : null;
    }
    return out;
  }

  function recalculateUnit(unit) {
    const primarySubjects = Array.isArray(unit.primarySubjects) ? unit.primarySubjects : [];
    const secondarySubjects = Array.isArray(unit.secondarySubjects) ? unit.secondarySubjects : [];
    const students = Array.isArray(unit.students) ? unit.students : [];

    unit.primarySubjects = primarySubjects.map((s) => ({
      code: String(s && s.code !== undefined ? s.code : "").trim(),
      credit:
        s && s.credit !== null && s.credit !== undefined && Number(s.credit) > 0
          ? roundTo(Number(s.credit), 3)
          : null,
    }));
    unit.secondarySubjects = secondarySubjects.map((c) => String(c || "").trim());
    unit.totalCredits = calculateUnitTotalCredits(unit.primarySubjects);

    unit.students = students.map((st) => {
      const primary = alignScoreArray(st.primary, unit.primarySubjects.length);
      const secondary = alignScoreArray(st.secondary, unit.secondarySubjects.length);
      const gpa = calculateStudentGpa(unit.primarySubjects, primary);
      const clean = {
        name: String(st.name || "").trim(),
        primary,
        secondary,
        gpa,
      };
      const aliases = normalizeAliases(st.aliases);
      if (aliases.length > 0) {
        clean.aliases = aliases;
      }
      return clean;
    });

    return unit;
  }

  function recalculateData(data) {
    let totalStudents = 0;
    const units = data.units || {};
    for (const unitKey of Object.keys(units)) {
      const unit = units[unitKey];
      unit.label = String(unit.label || unitKey).trim() || unitKey;
      unit.title = String(unit.title || `Trung đội ${unit.label}`).trim();
      recalculateUnit(unit);
      totalStudents += unit.students.length;
    }
    data.meta = {
      classUnit: sanitizeSingleLine((data.meta && data.meta.classUnit) || "c27") || "c27",
      year: sanitizeSingleLine((data.meta && data.meta.year) || "Năm 2") || "Năm 2",
      totalStudents,
    };
    return data;
  }

  function normalizeData(raw) {
    const cloned = cloneData(raw);
    return recalculateData(cloned);
  }

  function validateDataSchema(raw) {
    const errors = [];
    if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
      return { valid: false, errors: ["Dữ liệu gốc phải là một đối tượng JSON hợp lệ."] };
    }
    if (!raw.units || typeof raw.units !== "object" || Array.isArray(raw.units)) {
      return { valid: false, errors: ["Thiếu mục 'units' chứa danh sách các đơn vị."] };
    }
    const unitKeys = Object.keys(raw.units);
    if (unitKeys.length === 0) {
      return { valid: false, errors: ["Danh sách đơn vị không được để trống."] };
    }

    for (const unitKey of unitKeys) {
      if (!isValidUnitKey(unitKey)) {
        errors.push(`Mã đơn vị "${unitKey}" không hợp lệ (chỉ dùng chữ, số, '-' hoặc '_', không trùng tên dành riêng).`);
      }
      const unit = raw.units[unitKey];
      if (!unit || typeof unit !== "object" || Array.isArray(unit)) {
        errors.push(`Đơn vị "${unitKey}" không đúng định dạng.`);
        continue;
      }
      if (!Array.isArray(unit.primarySubjects)) {
        errors.push(`Đơn vị "${unitKey}" thiếu danh sách học phần chính (primarySubjects).`);
      } else {
        const seenCodes = new Set();
        unit.primarySubjects.forEach((subj, idx) => {
          if (!subj || typeof subj !== "object") {
            errors.push(`Đơn vị "${unitKey}": học phần chính #${idx + 1} không hợp lệ.`);
            return;
          }
          const code = String(subj.code || "").trim();
          if (!code) {
            errors.push(`Đơn vị "${unitKey}": học phần chính #${idx + 1} thiếu mã học phần.`);
          } else {
            const lower = code.toLowerCase();
            if (seenCodes.has(lower)) {
              errors.push(`Đơn vị "${unitKey}": mã học phần chính "${code}" bị trùng lặp.`);
            }
            seenCodes.add(lower);
          }
          const cr = parseCredit(subj.credit);
          if (!cr.ok) {
            errors.push(`Đơn vị "${unitKey}" - môn "${code}": ${cr.error}`);
          }
        });
      }

      if (!Array.isArray(unit.secondarySubjects)) {
        errors.push(`Đơn vị "${unitKey}" thiếu danh sách học phần phụ (secondarySubjects).`);
      } else {
        const seenSec = new Set();
        unit.secondarySubjects.forEach((code, idx) => {
          const clean = String(code || "").trim();
          if (!clean) {
            errors.push(`Đơn vị "${unitKey}": môn tham khảo #${idx + 1} thiếu mã.`);
          } else {
            const lower = clean.toLowerCase();
            if (seenSec.has(lower)) {
              errors.push(`Đơn vị "${unitKey}": môn tham khảo "${clean}" bị trùng lặp.`);
            }
            seenSec.add(lower);
          }
        });
      }

      if (!Array.isArray(unit.students)) {
        errors.push(`Đơn vị "${unitKey}" thiếu danh sách học viên (students).`);
      } else {
        unit.students.forEach((st, idx) => {
          if (!st || typeof st !== "object") {
            errors.push(`Đơn vị "${unitKey}": học viên #${idx + 1} không hợp lệ.`);
            return;
          }
          const name = String(st.name || "").trim();
          if (!name) {
            errors.push(`Đơn vị "${unitKey}": học viên #${idx + 1} bị thiếu họ tên.`);
          }
          if (!Array.isArray(st.primary)) {
            errors.push(`Đơn vị "${unitKey}" - "${name || `#${idx + 1}`}": thiếu mảng điểm chính.`);
          } else {
            st.primary.forEach((sc, sIdx) => {
              const p = parseScore(sc);
              if (!p.ok) {
                errors.push(`Đơn vị "${unitKey}" - "${name}" (môn chính #${sIdx + 1}): ${p.error}`);
              }
            });
          }
          if (st.secondary !== undefined && !Array.isArray(st.secondary)) {
            errors.push(`Đơn vị "${unitKey}" - "${name}": mảng điểm phụ không hợp lệ.`);
          } else if (Array.isArray(st.secondary)) {
            st.secondary.forEach((sc, sIdx) => {
              const p = parseScore(sc);
              if (!p.ok) {
                errors.push(`Đơn vị "${unitKey}" - "${name}" (môn phụ #${sIdx + 1}): ${p.error}`);
              }
            });
          }
        });
      }
    }

    return { valid: errors.length === 0, errors };
  }

  function computeDataHash(data) {
    const normalized = normalizeData(data);
    const str = JSON.stringify(normalized);
    let h1 = 0x811c9dc5;
    let h2 = 0x01000193;
    for (let i = 0; i < str.length; i += 1) {
      const ch = str.charCodeAt(i);
      h1 ^= ch;
      h1 = Math.imul(h1, 0x01000193);
      h2 ^= ch ^ (i & 0xff);
      h2 = Math.imul(h2, 0x85ebca6b);
    }
    return (h1 >>> 0).toString(16).padStart(8, "0") + (h2 >>> 0).toString(16).padStart(8, "0");
  }

  // ==================== CRUD OPERATIONS (TRANSACTIONAL) ====================

  function updateMeta(data, { classUnit, year }) {
    const cleanClass = sanitizeSingleLine(classUnit);
    const cleanYear = sanitizeSingleLine(year);
    if (!cleanClass) {
      return { ok: false, error: "Tên đại đội / đơn vị chung không được để trống." };
    }
    if (!cleanYear) {
      return { ok: false, error: "Năm học không được để trống." };
    }
    const next = cloneData(data);
    next.meta.classUnit = cleanClass;
    next.meta.year = cleanYear;
    return { ok: true, data: recalculateData(next) };
  }

  function addUnit(data, { key, title, copySubjectsFrom }) {
    const cleanKey = String(key || "").trim();
    if (!cleanKey) {
      return { ok: false, error: "Vui lòng nhập mã đơn vị (VD: b10)." };
    }
    if (!isValidUnitKey(cleanKey)) {
      return { ok: false, error: "Mã đơn vị chỉ gồm chữ cái không dấu, số, '-' hoặc '_' (tối đa 20 ký tự, không trùng từ khóa hệ thống)." };
    }
    const existing = Object.keys(data.units).find((k) => k.toLowerCase() === cleanKey.toLowerCase());
    if (existing) {
      return { ok: false, error: `Đơn vị "${existing}" đã tồn tại.` };
    }

    const next = cloneData(data);
    const sourceUnit = copySubjectsFrom && hasOwn(next.units, copySubjectsFrom) ? next.units[copySubjectsFrom] : null;
    const primarySubjects = sourceUnit
      ? sourceUnit.primarySubjects.map((s) => ({ code: s.code, credit: s.credit }))
      : [];
    const secondarySubjects = sourceUnit ? [...sourceUnit.secondarySubjects] : [];

    next.units[cleanKey] = {
      label: cleanKey,
      title: String(title || "").trim() || `Trung đội ${cleanKey}`,
      totalCredits: calculateUnitTotalCredits(primarySubjects),
      primarySubjects,
      secondarySubjects,
      students: [],
    };
    return { ok: true, data: recalculateData(next), unitKey: cleanKey };
  }

  function updateUnit(data, unitKey, { title }) {
    if (!hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const cleanTitle = String(title || "").trim();
    if (!cleanTitle) {
      return { ok: false, error: "Tên hiển thị của đơn vị không được để trống." };
    }
    const next = cloneData(data);
    next.units[unitKey].title = cleanTitle;
    return { ok: true, data: recalculateData(next) };
  }

  function deleteUnit(data, unitKey) {
    if (!hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    if (Object.keys(data.units).length <= 1) {
      return { ok: false, error: "Không thể xóa đơn vị cuối cùng. Hệ thống cần ít nhất 1 đơn vị." };
    }
    const next = cloneData(data);
    delete next.units[unitKey];
    return { ok: true, data: recalculateData(next) };
  }

  function addStudent(data, unitKey, payload) {
    if (!hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const name = String((payload && payload.name) || "").trim();
    if (!name) {
      return { ok: false, error: "Vui lòng nhập họ và tên học viên." };
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    const primary = new Array(unit.primarySubjects.length).fill(null);
    const secondary = new Array(unit.secondarySubjects.length).fill(null);

    if (payload && Array.isArray(payload.primary)) {
      for (let i = 0; i < Math.min(payload.primary.length, primary.length); i += 1) {
        const parsed = parseScore(payload.primary[i]);
        if (!parsed.ok) {
          return { ok: false, error: `Môn ${unit.primarySubjects[i].code}: ${parsed.error}` };
        }
        primary[i] = parsed.value;
      }
    }

    if (payload && Array.isArray(payload.secondary)) {
      for (let i = 0; i < Math.min(payload.secondary.length, secondary.length); i += 1) {
        const parsed = parseScore(payload.secondary[i]);
        if (!parsed.ok) {
          return { ok: false, error: `Môn phụ ${unit.secondarySubjects[i]}: ${parsed.error}` };
        }
        secondary[i] = parsed.value;
      }
    }

    const aliases = normalizeAliases(payload && payload.aliases);
    const student = {
      name,
      primary,
      secondary,
      gpa: calculateStudentGpa(unit.primarySubjects, primary),
    };
    if (aliases.length > 0) {
      student.aliases = aliases;
    }

    unit.students.push(student);
    const studentIndex = unit.students.length - 1;
    return { ok: true, data: recalculateData(next), studentIndex };
  }

  function bulkAddStudents(data, unitKey, rawText) {
    if (!hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const lines = String(rawText || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (lines.length === 0) {
      return { ok: false, error: "Danh sách trống. Vui lòng nhập ít nhất 1 họ và tên (mỗi dòng 1 người)." };
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    let added = 0;
    for (const line of lines) {
      // Bỏ số thứ tự đứng đầu nếu người dùng copy cả cột STT + Họ tên (VD: "1\tNguyễn Văn A" hoặc "1. Nguyễn Văn A")
      let cleanName = "";
      if (line.includes("\t")) {
        const parts = line.split("\t").map((p) => p.trim());
        const nonEmpty = parts.filter(Boolean);
        if (nonEmpty.length === 0) continue;
        if (/^\d+[.)]?$/.test(parts[0])) {
          cleanName = parts.slice(1).find(Boolean) || "";
        } else {
          cleanName = nonEmpty[0];
        }
      } else {
        cleanName = line.replace(/^\d+\s*[.)\-]\s+/, "").trim();
      }
      if (!cleanName || /^\d+[.)\-]?$/.test(cleanName)) continue;

      unit.students.push({
        name: cleanName,
        primary: new Array(unit.primarySubjects.length).fill(null),
        secondary: new Array(unit.secondarySubjects.length).fill(null),
        gpa: null,
      });
      added += 1;
    }

    if (added === 0) {
      return { ok: false, error: "Không tìm thấy họ tên hợp lệ nào trong danh sách." };
    }
    return { ok: true, data: recalculateData(next), addedCount: added };
  }

  function updateStudent(data, unitKey, studentIndex, payload) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || !unitRef.students[studentIndex]) {
      return { ok: false, error: "Không tìm thấy học viên cần cập nhật." };
    }
    const name = String((payload && payload.name) || "").trim();
    if (!name) {
      return { ok: false, error: "Họ và tên học viên không được để trống." };
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    const student = unit.students[studentIndex];

    if (payload && Array.isArray(payload.primary)) {
      const nextPrimary = new Array(unit.primarySubjects.length).fill(null);
      for (let i = 0; i < Math.min(payload.primary.length, nextPrimary.length); i += 1) {
        const parsed = parseScore(payload.primary[i]);
        if (!parsed.ok) {
          return { ok: false, error: `Môn ${unit.primarySubjects[i].code}: ${parsed.error}` };
        }
        nextPrimary[i] = parsed.value;
      }
      student.primary = nextPrimary;
    }

    if (payload && Array.isArray(payload.secondary)) {
      const nextSecondary = new Array(unit.secondarySubjects.length).fill(null);
      for (let i = 0; i < Math.min(payload.secondary.length, nextSecondary.length); i += 1) {
        const parsed = parseScore(payload.secondary[i]);
        if (!parsed.ok) {
          return { ok: false, error: `Môn phụ ${unit.secondarySubjects[i]}: ${parsed.error}` };
        }
        nextSecondary[i] = parsed.value;
      }
      student.secondary = nextSecondary;
    }

    student.name = name;
    if (payload && payload.aliases !== undefined) {
      const aliases = normalizeAliases(payload.aliases);
      if (aliases.length > 0) {
        student.aliases = aliases;
      } else {
        delete student.aliases;
      }
    }

    return { ok: true, data: recalculateData(next) };
  }

  function setStudentScore(data, unitKey, studentIndex, group, subjectIndex, rawScore) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || !unitRef.students[studentIndex]) {
      return { ok: false, error: "Không tìm thấy học viên." };
    }
    const isPrimary = group === "primary";
    const subjects = isPrimary ? unitRef.primarySubjects : unitRef.secondarySubjects;
    if (subjectIndex < 0 || subjectIndex >= subjects.length) {
      return { ok: false, error: "Không tìm thấy học phần tương ứng." };
    }
    const parsed = parseScore(rawScore);
    if (!parsed.ok) {
      return parsed;
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    const student = unit.students[studentIndex];
    if (isPrimary) {
      student.primary[subjectIndex] = parsed.value;
      student.gpa = calculateStudentGpa(unit.primarySubjects, student.primary);
    } else {
      student.secondary[subjectIndex] = parsed.value;
    }
    return { ok: true, data: next, value: parsed.value, gpa: student.gpa };
  }

  function moveStudentToUnit(data, fromUnitKey, studentIndex, toUnitKey) {
    if (!hasOwn(data.units, fromUnitKey) || !data.units[fromUnitKey].students[studentIndex]) {
      return { ok: false, error: "Không tìm thấy học viên cần chuyển đơn vị." };
    }
    if (!hasOwn(data.units, toUnitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị đích "${toUnitKey}".` };
    }
    if (fromUnitKey === toUnitKey) {
      return { ok: false, error: "Đơn vị đích trùng với đơn vị hiện tại." };
    }

    const next = cloneData(data);
    const fromUnit = next.units[fromUnitKey];
    const toUnit = next.units[toUnitKey];
    const [student] = fromUnit.students.splice(studentIndex, 1);

    // Ánh xạ điểm theo mã học phần (không phụ thuộc thứ tự cột giữa các đơn vị)
    const primaryScoreByCode = new Map();
    fromUnit.primarySubjects.forEach((subj, idx) => {
      primaryScoreByCode.set(subj.code.trim().toLowerCase(), student.primary[idx]);
    });
    const secondaryScoreByCode = new Map();
    fromUnit.secondarySubjects.forEach((code, idx) => {
      secondaryScoreByCode.set(code.trim().toLowerCase(), student.secondary[idx]);
    });

    const mappedPrimary = toUnit.primarySubjects.map((subj) => {
      const k = subj.code.trim().toLowerCase();
      return primaryScoreByCode.has(k) ? primaryScoreByCode.get(k) : null;
    });
    const mappedSecondary = toUnit.secondarySubjects.map((code) => {
      const k = code.trim().toLowerCase();
      return secondaryScoreByCode.has(k) ? secondaryScoreByCode.get(k) : null;
    });

    const moved = {
      name: student.name,
      primary: mappedPrimary,
      secondary: mappedSecondary,
      gpa: calculateStudentGpa(toUnit.primarySubjects, mappedPrimary),
    };
    if (Array.isArray(student.aliases) && student.aliases.length > 0) {
      moved.aliases = [...student.aliases];
    }

    toUnit.students.push(moved);
    return { ok: true, data: recalculateData(next), newIndex: toUnit.students.length - 1 };
  }

  function deleteStudent(data, unitKey, studentIndex) {
    if (!hasOwn(data.units, unitKey) || !data.units[unitKey].students[studentIndex]) {
      return { ok: false, error: "Không tìm thấy học viên cần xóa." };
    }
    const next = cloneData(data);
    const removed = next.units[unitKey].students.splice(studentIndex, 1)[0];
    return { ok: true, data: recalculateData(next), removed };
  }

  function addPrimarySubject(data, unitKey, { code, credit, applyAllUnits }) {
    const cleanCode = String(code || "").trim();
    if (!cleanCode) {
      return { ok: false, error: "Vui lòng nhập mã học phần (VD: H15)." };
    }
    const parsedCredit = parseCredit(credit);
    if (!parsedCredit.ok) {
      return parsedCredit;
    }

    const targetUnits = applyAllUnits ? Object.keys(data.units) : [unitKey];
    if (!applyAllUnits && !hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }

    const next = cloneData(data);
    const addedUnits = [];
    const skippedUnits = [];

    for (const uKey of targetUnits) {
      const unit = next.units[uKey];
      const dup = unit.primarySubjects.some((s) => s.code.trim().toLowerCase() === cleanCode.toLowerCase());
      if (dup) {
        if (!applyAllUnits) {
          return { ok: false, error: `Học phần "${cleanCode}" đã tồn tại tại đơn vị ${uKey}.` };
        }
        skippedUnits.push(uKey);
        continue;
      }
      unit.primarySubjects.push({ code: cleanCode, credit: parsedCredit.value });
      unit.students.forEach((st) => {
        st.primary.push(null);
      });
      addedUnits.push(uKey);
    }

    if (addedUnits.length === 0) {
      return { ok: false, error: `Học phần "${cleanCode}" đã tồn tại ở tất cả đơn vị.` };
    }

    return {
      ok: true,
      data: recalculateData(next),
      addedUnits,
      skippedUnits,
    };
  }

  function updatePrimarySubject(data, unitKey, subjectIndex, { code, credit }) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || !unitRef.primarySubjects[subjectIndex]) {
      return { ok: false, error: "Không tìm thấy học phần cần chỉnh sửa." };
    }
    const cleanCode = String(code || "").trim();
    if (!cleanCode) {
      return { ok: false, error: "Mã học phần không được để trống." };
    }
    const parsedCredit = parseCredit(credit);
    if (!parsedCredit.ok) {
      return parsedCredit;
    }

    const dup = unitRef.primarySubjects.some(
      (s, idx) => idx !== subjectIndex && s.code.trim().toLowerCase() === cleanCode.toLowerCase()
    );
    if (dup) {
      return { ok: false, error: `Mã học phần "${cleanCode}" đã tồn tại tại đơn vị ${unitKey}.` };
    }

    const next = cloneData(data);
    next.units[unitKey].primarySubjects[subjectIndex] = {
      code: cleanCode,
      credit: parsedCredit.value,
    };
    return { ok: true, data: recalculateData(next) };
  }

  function movePrimarySubject(data, unitKey, fromIndex, toIndex) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const len = unitRef.primarySubjects.length;
    if (fromIndex < 0 || fromIndex >= len || toIndex < 0 || toIndex >= len) {
      return { ok: false, error: "Vị trí sắp xếp không hợp lệ." };
    }
    if (fromIndex === toIndex) {
      return { ok: true, data: cloneData(data) };
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    const [movedSubj] = unit.primarySubjects.splice(fromIndex, 1);
    unit.primarySubjects.splice(toIndex, 0, movedSubj);
    unit.students.forEach((st) => {
      const [movedScore] = st.primary.splice(fromIndex, 1);
      st.primary.splice(toIndex, 0, movedScore);
    });
    return { ok: true, data: recalculateData(next) };
  }

  function deletePrimarySubject(data, unitKey, subjectIndex) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || !unitRef.primarySubjects[subjectIndex]) {
      return { ok: false, error: "Không tìm thấy học phần cần xóa." };
    }
    const next = cloneData(data);
    const unit = next.units[unitKey];
    const removed = unit.primarySubjects.splice(subjectIndex, 1)[0];
    unit.students.forEach((st) => {
      st.primary.splice(subjectIndex, 1);
    });
    return { ok: true, data: recalculateData(next), removed };
  }

  function addSecondarySubject(data, unitKey, { code, applyAllUnits }) {
    const cleanCode = String(code || "").trim();
    if (!cleanCode) {
      return { ok: false, error: "Vui lòng nhập mã môn tham khảo." };
    }
    const targetUnits = applyAllUnits ? Object.keys(data.units) : [unitKey];
    if (!applyAllUnits && !hasOwn(data.units, unitKey)) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }

    const next = cloneData(data);
    const addedUnits = [];
    const skippedUnits = [];
    for (const uKey of targetUnits) {
      const unit = next.units[uKey];
      const dup = unit.secondarySubjects.some((c) => c.trim().toLowerCase() === cleanCode.toLowerCase());
      if (dup) {
        if (!applyAllUnits) {
          return { ok: false, error: `Môn tham khảo "${cleanCode}" đã tồn tại tại đơn vị ${uKey}.` };
        }
        skippedUnits.push(uKey);
        continue;
      }
      unit.secondarySubjects.push(cleanCode);
      unit.students.forEach((st) => {
        st.secondary.push(null);
      });
      addedUnits.push(uKey);
    }

    if (addedUnits.length === 0) {
      return { ok: false, error: `Môn tham khảo "${cleanCode}" đã tồn tại ở tất cả đơn vị.` };
    }
    return { ok: true, data: recalculateData(next), addedUnits, skippedUnits };
  }

  function updateSecondarySubject(data, unitKey, subjectIndex, { code }) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || unitRef.secondarySubjects[subjectIndex] === undefined) {
      return { ok: false, error: "Không tìm thấy môn tham khảo cần sửa." };
    }
    const cleanCode = String(code || "").trim();
    if (!cleanCode) {
      return { ok: false, error: "Mã môn tham khảo không được để trống." };
    }
    const dup = unitRef.secondarySubjects.some(
      (c, idx) => idx !== subjectIndex && c.trim().toLowerCase() === cleanCode.toLowerCase()
    );
    if (dup) {
      return { ok: false, error: `Môn tham khảo "${cleanCode}" đã tồn tại tại đơn vị ${unitKey}.` };
    }

    const next = cloneData(data);
    next.units[unitKey].secondarySubjects[subjectIndex] = cleanCode;
    return { ok: true, data: recalculateData(next) };
  }

  function moveSecondarySubject(data, unitKey, fromIndex, toIndex) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const len = unitRef.secondarySubjects.length;
    if (fromIndex < 0 || fromIndex >= len || toIndex < 0 || toIndex >= len) {
      return { ok: false, error: "Vị trí sắp xếp không hợp lệ." };
    }
    if (fromIndex === toIndex) {
      return { ok: true, data: cloneData(data) };
    }
    const next = cloneData(data);
    const unit = next.units[unitKey];
    const [moved] = unit.secondarySubjects.splice(fromIndex, 1);
    unit.secondarySubjects.splice(toIndex, 0, moved);
    unit.students.forEach((st) => {
      const [movedScore] = st.secondary.splice(fromIndex, 1);
      st.secondary.splice(toIndex, 0, movedScore);
    });
    return { ok: true, data: recalculateData(next) };
  }

  function deleteSecondarySubject(data, unitKey, subjectIndex) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef || unitRef.secondarySubjects[subjectIndex] === undefined) {
      return { ok: false, error: "Không tìm thấy môn tham khảo cần xóa." };
    }
    const next = cloneData(data);
    const unit = next.units[unitKey];
    const removed = unit.secondarySubjects.splice(subjectIndex, 1)[0];
    unit.students.forEach((st) => {
      st.secondary.splice(subjectIndex, 1);
    });
    return { ok: true, data: recalculateData(next), removed };
  }

  function updateAllPrimarySubjects(data, unitKey, items) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    if (!Array.isArray(items) || items.length !== unitRef.primarySubjects.length) {
      return { ok: false, error: "Danh sách học phần cần lưu không khớp với đơn vị hiện tại." };
    }
    const seen = new Set();
    const cleaned = [];
    for (let i = 0; i < items.length; i += 1) {
      const cleanCode = String((items[i] && items[i].code) || "").trim();
      if (!cleanCode) {
        return { ok: false, error: `Học phần dòng #${i + 1}: mã học phần không được để trống.` };
      }
      const lower = cleanCode.toLowerCase();
      if (seen.has(lower)) {
        return { ok: false, error: `Mã học phần "${cleanCode}" bị trùng lặp tại đơn vị ${unitKey}.` };
      }
      seen.add(lower);
      const parsedCredit = parseCredit(items[i].credit);
      if (!parsedCredit.ok) {
        return { ok: false, error: `Học phần "${cleanCode}": ${parsedCredit.error}` };
      }
      cleaned.push({ code: cleanCode, credit: parsedCredit.value });
    }
    const next = cloneData(data);
    next.units[unitKey].primarySubjects = cleaned;
    return { ok: true, data: recalculateData(next) };
  }

  function updateAllSecondarySubjects(data, unitKey, codes) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    if (!Array.isArray(codes) || codes.length !== unitRef.secondarySubjects.length) {
      return { ok: false, error: "Danh sách môn tham khảo cần lưu không khớp với đơn vị hiện tại." };
    }
    const seen = new Set();
    const cleaned = [];
    for (let i = 0; i < codes.length; i += 1) {
      const cleanCode = String(codes[i] || "").trim();
      if (!cleanCode) {
        return { ok: false, error: `Môn tham khảo dòng #${i + 1}: mã môn không được để trống.` };
      }
      const lower = cleanCode.toLowerCase();
      if (seen.has(lower)) {
        return { ok: false, error: `Môn tham khảo "${cleanCode}" bị trùng lặp tại đơn vị ${unitKey}.` };
      }
      seen.add(lower);
      cleaned.push(cleanCode);
    }
    const next = cloneData(data);
    next.units[unitKey].secondarySubjects = cleaned;
    return { ok: true, data: recalculateData(next) };
  }

  // ==================== BULK SCORE IMPORT ====================

  function matchStudentByName(unit, rawName) {
    const qStrict = normalizeStrict(rawName);
    const qNorm = normalizeText(rawName);
    if (!qNorm) return [];

    const exactStrict = [];
    const exactNorm = [];
    unit.students.forEach((st, idx) => {
      const variants = [st.name].concat(Array.isArray(st.aliases) ? st.aliases : []);
      if (variants.some((v) => normalizeStrict(v) === qStrict)) {
        exactStrict.push(idx);
      } else if (variants.some((v) => normalizeText(v) === qNorm)) {
        exactNorm.push(idx);
      }
    });
    if (exactStrict.length > 0) return exactStrict;
    return exactNorm;
  }

  /**
   * Phân tích dữ liệu dán từ Excel cho 1 học phần.
   * mode = "order": mỗi dòng 1 điểm, khớp theo STT danh sách hiện tại của đơn vị.
   * mode = "name": mỗi dòng dạng "Họ và tên <Tab hoặc ; hoặc |> Điểm".
   */
  function parseBulkScores(unit, group, subjectIndex, rawText, mode) {
    const isPrimary = group === "primary";
    const scoresKey = isPrimary ? "primary" : "secondary";
    const subjects = unit && (isPrimary ? unit.primarySubjects : unit.secondarySubjects);

    if (!unit || !Array.isArray(subjects) || !Number.isInteger(subjectIndex) || subjectIndex < 0 || subjectIndex >= subjects.length) {
      return {
        rows: [],
        validCount: 0,
        errorCount: 0,
        warnings: ["Chưa chọn học phần hợp lệ để nhập điểm."],
      };
    }

    // Bỏ dòng trống ở cuối (Excel copy hay kèm \r\n cuối cùng)
    const rawLines = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    while (rawLines.length > 0 && rawLines[rawLines.length - 1].trim() === "") {
      rawLines.pop();
    }

    if (rawLines.length === 0) {
      return {
        rows: [],
        validCount: 0,
        errorCount: 0,
        warnings: ["Chưa có dữ liệu điểm nào được dán."],
      };
    }

    const rows = [];
    const warnings = [];
    let validCount = 0;
    let errorCount = 0;

    if (mode === "order") {
      if (unit.students.length === 0) {
        warnings.push("Đơn vị hiện chưa có học viên nào để nhập điểm.");
        return { rows, validCount, errorCount, warnings };
      }
      if (rawLines.length > unit.students.length) {
        warnings.push(
          `Số dòng dán (${rawLines.length}) nhiều hơn số học viên của đơn vị (${unit.students.length}). Các dòng dư sẽ bị bỏ qua.`
        );
      }
      const limit = Math.min(rawLines.length, unit.students.length);
      for (let i = 0; i < limit; i += 1) {
        const st = unit.students[i];
        const rawVal = rawLines[i].trim();
        const parsed = parseScore(rawVal);
        const oldScore = st[scoresKey][subjectIndex];
        if (parsed.ok) {
          validCount += 1;
          rows.push({
            lineNo: i + 1,
            studentIndex: i,
            studentName: st.name,
            oldScore,
            newScore: parsed.value,
            status: "ok",
            message: oldScore === parsed.value ? "Không đổi" : "Sẽ cập nhật",
          });
        } else {
          errorCount += 1;
          rows.push({
            lineNo: i + 1,
            studentIndex: i,
            studentName: st.name,
            oldScore,
            newScore: null,
            status: "error",
            message: parsed.error,
          });
        }
      }
      return { rows, validCount, errorCount, warnings };
    }

    // mode === "name"
    const seenStudents = new Set();
    rawLines.forEach((line, idx) => {
      const trimmed = line.trim();
      if (!trimmed) return;

      let namePart = "";
      let scorePart = "";
      let parseLineError = null;

      if (line.includes("\t")) {
        const parts = line.split("\t");
        if (parts.length >= 3 && /^\d+\.?$/.test(parts[0].trim())) {
          namePart = parts[1].trim();
          const restNonEmpty = parts.slice(2).map((p) => p.trim()).filter(Boolean);
          if (restNonEmpty.length > 1) {
            parseLineError = "Dòng có nhiều hơn 1 cột điểm (chỉ dán STT + Họ tên + 1 cột Điểm).";
          } else {
            scorePart = parts[2].trim();
          }
        } else if (parts.length === 2 && /^\d+\.?$/.test(parts[0].trim())) {
          // Dòng chỉ có STT + Họ tên, thiếu cột điểm
          namePart = parts[1].trim();
          parseLineError = "Thiếu cột điểm (nhập '-' nếu muốn xóa điểm).";
        } else {
          namePart = parts[0].trim();
          const scoreCols = parts.slice(1).map((p) => p.trim());
          const nonEmptyCols = scoreCols.filter(Boolean);
          if (nonEmptyCols.length > 1) {
            parseLineError = "Dòng có nhiều hơn 1 cột điểm (vui lòng chỉ dán 2 cột: Họ tên và Điểm).";
          } else if (nonEmptyCols.length === 1) {
            scorePart = nonEmptyCols[0];
          } else {
            scorePart = "";
          }
        }
      } else if (trimmed.includes(";") || trimmed.includes("|")) {
        const parts = trimmed.split(/[;|]/).map((p) => p.trim());
        namePart = parts[0] || "";
        const nonEmptyCols = parts.slice(1).filter(Boolean);
        if (nonEmptyCols.length > 1) {
          parseLineError = "Dòng có nhiều hơn 1 giá trị điểm.";
        } else {
          scorePart = parts[1] || "";
        }
      } else {
        // Thử tách phần số hoặc dấu gạch ở cuối dòng: "Phan Nhật Hoàng 8.5" / "8,5" / "-" / "—" / "–"
        const m = trimmed.match(/^(.+?)\s+(-?\d+(?:[.,]\d+)?|-|—|–)$/);
        if (m) {
          namePart = m[1].trim();
          scorePart = m[2].trim();
        } else {
          namePart = trimmed;
          parseLineError = "Thiếu giá trị điểm ở cuối dòng (nhập '-' nếu muốn xóa điểm).";
        }
      }

      const matches = matchStudentByName(unit, namePart);
      if (matches.length === 0) {
        errorCount += 1;
        rows.push({
          lineNo: idx + 1,
          studentIndex: -1,
          studentName: namePart || trimmed,
          oldScore: null,
          newScore: null,
          status: "error",
          message: "Không tìm thấy họ tên này trong đơn vị.",
        });
        return;
      }
      if (matches.length > 1) {
        errorCount += 1;
        rows.push({
          lineNo: idx + 1,
          studentIndex: -1,
          studentName: namePart,
          oldScore: null,
          newScore: null,
          status: "error",
          message: `Có ${matches.length} học viên trùng tên "${namePart}", vui lòng sửa trực tiếp trên bảng.`,
        });
        return;
      }

      const studentIndex = matches[0];
      const st = unit.students[studentIndex];
      const oldScore = st[scoresKey][subjectIndex];

      if (parseLineError) {
        errorCount += 1;
        rows.push({
          lineNo: idx + 1,
          studentIndex,
          studentName: st.name,
          oldScore,
          newScore: null,
          status: "error",
          message: parseLineError,
        });
        return;
      }

      const parsed = parseScore(scorePart);
      if (!parsed.ok) {
        errorCount += 1;
        rows.push({
          lineNo: idx + 1,
          studentIndex,
          studentName: st.name,
          oldScore,
          newScore: null,
          status: "error",
          message: parsed.error,
        });
        return;
      }

      if (seenStudents.has(studentIndex)) {
        warnings.push(`Học viên "${st.name}" xuất hiện lặp lại ở dòng ${idx + 1} (giá trị sau sẽ ghi đè).`);
      }
      seenStudents.add(studentIndex);

      validCount += 1;
      rows.push({
        lineNo: idx + 1,
        studentIndex,
        studentName: st.name,
        oldScore,
        newScore: parsed.value,
        status: "ok",
        message: oldScore === parsed.value ? "Không đổi" : "Sẽ cập nhật",
      });
    });

    return { rows, validCount, errorCount, warnings };
  }

  function applyBulkScores(data, unitKey, group, subjectIndex, parsedRows) {
    const unitRef = hasOwn(data.units, unitKey) ? data.units[unitKey] : null;
    if (!unitRef) {
      return { ok: false, error: `Không tìm thấy đơn vị "${unitKey}".` };
    }
    const isPrimary = group === "primary";
    const subjects = isPrimary ? unitRef.primarySubjects : unitRef.secondarySubjects;
    if (!Number.isInteger(subjectIndex) || subjectIndex < 0 || subjectIndex >= subjects.length) {
      return { ok: false, error: "Học phần không hợp lệ." };
    }
    const validRows = (parsedRows || []).filter((r) => r.status === "ok" && r.studentIndex >= 0);
    if (validRows.length === 0) {
      return { ok: false, error: "Không có dòng hợp lệ nào để cập nhật." };
    }

    const next = cloneData(data);
    const unit = next.units[unitKey];
    const key = isPrimary ? "primary" : "secondary";
    const updatedSet = new Set();

    for (const row of validRows) {
      if (unit.students[row.studentIndex]) {
        unit.students[row.studentIndex][key][subjectIndex] = row.newScore;
        updatedSet.add(row.studentIndex);
      }
    }

    return { ok: true, data: recalculateData(next), updatedCount: updatedSet.size };
  }

  // ==================== STATS & SERIALIZATION ====================

  function computeUnitStats(unit) {
    const tiers = { excellent: 0, good: 0, pass: 0, fail: 0, neutral: 0 };
    let gpaSumCenti = typeof BigInt === "function" ? BigInt(0) : 0;
    let gpaSumFloat = 0;
    let gpaCount = 0;
    let missingWeightedCells = 0;

    const weightedIndices = [];
    unit.primarySubjects.forEach((s, idx) => {
      if (s.credit !== null && s.credit !== undefined && s.credit > 0) {
        weightedIndices.push(idx);
      }
    });

    for (const st of unit.students) {
      const tier = getTier(st.gpa);
      tiers[tier.key] = (tiers[tier.key] || 0) + 1;
      if (st.gpa !== null && st.gpa !== undefined && Number.isFinite(Number(st.gpa))) {
        const g = roundTo(Number(st.gpa), 2);
        if (typeof BigInt === "function") {
          gpaSumCenti += BigInt(Math.round(g * 100));
        } else {
          gpaSumFloat += g;
        }
        gpaCount += 1;
      }
      for (const idx of weightedIndices) {
        if (st.primary[idx] === null || st.primary[idx] === undefined) {
          missingWeightedCells += 1;
        }
      }
    }

    let avgGpa = null;
    if (gpaCount > 0) {
      if (typeof BigInt === "function") {
        const c = BigInt(gpaCount);
        const q = (gpaSumCenti * BigInt(2) + c) / (c * BigInt(2));
        avgGpa = Number(q) / 100;
      } else {
        avgGpa = roundTo(gpaSumFloat / gpaCount, 2);
      }
    }

    return {
      studentCount: unit.students.length,
      primaryCount: unit.primarySubjects.length,
      secondaryCount: unit.secondarySubjects.length,
      totalCredits: unit.totalCredits,
      avgGpa,
      tiers,
      missingWeightedCells,
    };
  }

  function safeJsonStringify(val) {
    return JSON.stringify(val)
      .replace(/\u2028/g, "\\u2028")
      .replace(/\u2029/g, "\\u2029");
  }

  /**
   * Xuất nội dung file data.js sạch sẽ, định dạng nhất quán theo từng dòng học viên
   * giúp diff trên GitHub gọn gàng, dễ kiểm soát.
   */
  function serializeDataJs(rawData) {
    const data = normalizeData(rawData);
    const unitKeys = Object.keys(data.units);
    const unitBlocks = unitKeys.map((unitKey) => {
      const u = data.units[unitKey];
      const studentLines = u.students.map((st) => `        ${safeJsonStringify(st)}`);
      const studentsBlock =
        studentLines.length > 0 ? `[\n${studentLines.join(",\n")}\n      ]` : "[]";

      return [
        `    ${safeJsonStringify(unitKey)}: {`,
        `      "label": ${safeJsonStringify(u.label)},`,
        `      "title": ${safeJsonStringify(u.title)},`,
        `      "totalCredits": ${safeJsonStringify(u.totalCredits)},`,
        `      "primarySubjects": ${safeJsonStringify(u.primarySubjects)},`,
        `      "secondarySubjects": ${safeJsonStringify(u.secondarySubjects)},`,
        `      "students": ${studentsBlock}`,
        `    }`,
      ].join("\n");
    });

    const safeYear = sanitizeSingleLine(data.meta.year);
    const safeClassUnit = sanitizeSingleLine(data.meta.classUnit);
    const safeUnits = unitKeys.map(sanitizeSingleLine).join(", ");

    const headerComment = [
      `// Dữ liệu điểm học phần ${safeYear} - Đại đội ${safeClassUnit} (${safeUnits})`,
      `// Được xuất tự động từ Bảng điều khiển quản trị — Điểm TB tính chính xác theo công thức hệ số.`,
    ].join("\n");

    return (
      headerComment +
      "\nwindow.GRADE_DATA = {\n" +
      `  "meta": ${safeJsonStringify(data.meta)},\n` +
      `  "units": {\n` +
      unitBlocks.join(",\n") +
      "\n  }\n};\n"
    );
  }

  function findBalancedJsonEnd(str, startIdx) {
    let depth = 0;
    let inString = false;
    let escaped = false;
    for (let i = startIdx; i < str.length; i += 1) {
      const ch = str[i];
      if (inString) {
        if (escaped) {
          escaped = false;
        } else if (ch === "\\") {
          escaped = true;
        } else if (ch === '"') {
          inString = false;
        }
        continue;
      }
      if (ch === '"') {
        inString = true;
      } else if (ch === "{") {
        depth += 1;
      } else if (ch === "}") {
        depth -= 1;
        if (depth === 0) {
          return i;
        }
      }
    }
    return -1;
  }

  function findGradeDataStartBrace(raw) {
    const marker = "window.GRADE_DATA";
    let i = 0;
    while (i < raw.length) {
      const ch = raw[i];
      const next = raw[i + 1];
      // Bỏ qua comment // ...
      if (ch === "/" && next === "/") {
        i += 2;
        while (i < raw.length && raw[i] !== "\n" && raw[i] !== "\r") i += 1;
        continue;
      }
      // Bỏ qua comment /* ... */
      if (ch === "/" && next === "*") {
        i += 2;
        while (i < raw.length && !(raw[i] === "*" && raw[i + 1] === "/")) i += 1;
        i += 2;
        continue;
      }
      if (raw.startsWith(marker, i)) {
        const before = i > 0 ? raw[i - 1] : "";
        const afterIdx = i + marker.length;
        const after = raw[afterIdx] || "";
        if (!/[A-Za-z0-9_$]/.test(before) && !/[A-Za-z0-9_$]/.test(after)) {
          let j = afterIdx;
          while (j < raw.length && /\s/.test(raw[j])) j += 1;
          if (raw[j] === "=") {
            j += 1;
            while (j < raw.length && /\s/.test(raw[j])) j += 1;
            if (raw[j] === "{") {
              return j;
            }
          }
        }
      }
      i += 1;
    }
    return -1;
  }

  function extractJsonFromDataJs(text) {
    const raw = String(text || "").replace(/^\uFEFF/, "").trim();
    if (!raw) {
      return { ok: false, error: "Nội dung file trống." };
    }
    // Trường hợp JSON thuần
    if (raw.startsWith("{")) {
      try {
        return { ok: true, obj: JSON.parse(raw) };
      } catch (err) {
        return { ok: false, error: `Lỗi cú pháp JSON: ${err.message}` };
      }
    }
    // Trường hợp file data.js: tìm window.GRADE_DATA = { ... } ngoài comment
    const firstBrace = findGradeDataStartBrace(raw);
    if (firstBrace === -1) {
      return { ok: false, error: "Không tìm thấy 'window.GRADE_DATA = { ... }' hoặc đối tượng JSON hợp lệ." };
    }
    const lastBrace = findBalancedJsonEnd(raw, firstBrace);
    if (lastBrace === -1 || lastBrace <= firstBrace) {
      return { ok: false, error: "Cấu trúc file data.js không hợp lệ (ngoặc nhọn không cân bằng)." };
    }
    const jsonSlice = raw.slice(firstBrace, lastBrace + 1);
    try {
      return { ok: true, obj: JSON.parse(jsonSlice) };
    } catch (err) {
      return { ok: false, error: `Không thể đọc dữ liệu trong data.js: ${err.message}` };
    }
  }

  function parseImportedFile(text) {
    const extracted = extractJsonFromDataJs(text);
    if (!extracted.ok) {
      return { ok: false, error: extracted.error };
    }
    const validation = validateDataSchema(extracted.obj);
    if (!validation.valid) {
      return {
        ok: false,
        error: validation.errors.slice(0, 6).join("\n"),
        errors: validation.errors,
      };
    }
    return { ok: true, data: normalizeData(extracted.obj) };
  }

  function csvCell(val, protectFormula) {
    let str = val === null || val === undefined ? "" : String(val);
    if (protectFormula && /^[=+\-@\t\r]/.test(str)) {
      str = "'" + str;
    }
    if (/[",\r\n]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  }

  function exportUnitCsv(unit) {
    const headers = [
      "STT",
      "Họ và tên",
      ...unit.primarySubjects.map((s) =>
        s.credit !== null ? `${s.code} (HS ${formatCredit(s.credit)})` : `${s.code} (Chưa gắn HS)`
      ),
      "Điểm TB",
      "Xếp loại",
      ...unit.secondarySubjects.map((c) => `${c} (C-H)`),
    ];

    const lines = [headers.map((h) => csvCell(h, true)).join(",")];
    unit.students.forEach((st, idx) => {
      const tier = getTier(st.gpa);
      const row = [
        idx + 1,
        st.name,
        ...unit.primarySubjects.map((_, sIdx) => {
          const v = st.primary[sIdx];
          return v === null || v === undefined ? "" : formatScore(v);
        }),
        st.gpa === null || st.gpa === undefined ? "" : formatGpa(st.gpa),
        tier.label,
        ...unit.secondarySubjects.map((_, sIdx) => {
          const v = st.secondary[sIdx];
          return v === null || v === undefined ? "" : formatScore(v);
        }),
      ];
      lines.push(
        row
          .map((cell, cIdx) => csvCell(cell, cIdx === 1))
          .join(",")
      );
    });

    return "\uFEFF" + lines.join("\r\n");
  }

  // ==================== UTF-8 SAFE BASE64 ====================

  function utf8ToBase64(str) {
    const input = String(str || "");
    if (typeof Buffer === "function" && typeof TextEncoder === "undefined") {
      return Buffer.from(input, "utf8").toString("base64");
    }
    const bytes = new TextEncoder().encode(input);
    let binary = "";
    const chunkSize = 0x8000;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      const slice = bytes.subarray(i, i + chunkSize);
      binary += String.fromCharCode.apply(null, slice);
    }
    if (typeof btoa === "function") {
      return btoa(binary);
    }
    return Buffer.from(bytes).toString("base64");
  }

  function base64ToUtf8(b64) {
    const clean = String(b64 || "").replace(/\s+/g, "");
    if (typeof atob === "function") {
      const binary = atob(clean);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i += 1) {
        bytes[i] = binary.charCodeAt(i);
      }
      return new TextDecoder("utf-8").decode(bytes);
    }
    return Buffer.from(clean, "base64").toString("utf8");
  }

  // ==================== LOCAL DRAFT STORAGE ====================

  function getStorageSafe(kind) {
    try {
      const target = kind === "session" ? globalThis.sessionStorage : globalThis.localStorage;
      if (!target) return null;
      const probe = "__c27_probe__";
      target.setItem(probe, "1");
      target.removeItem(probe);
      return target;
    } catch (_) {
      return null;
    }
  }

  function readDraft(storage) {
    const store = storage || getStorageSafe("local");
    if (!store) return null;
    try {
      const raw = store.getItem(DRAFT_STORAGE_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || !parsed.data) return null;
      const check = validateDataSchema(parsed.data);
      if (!check.valid) return null;
      return {
        baseHash: String(parsed.baseHash || ""),
        publishedHash: parsed.publishedHash ? String(parsed.publishedHash) : null,
        publishedAt: parsed.publishedAt || null,
        savedAt: parsed.savedAt || null,
        data: normalizeData(parsed.data),
      };
    } catch (_) {
      return null;
    }
  }

  function saveDraft(data, baseHash, options, storage) {
    const store = storage || getStorageSafe("local");
    if (!store) return { ok: false, error: "Trình duyệt không cho phép lưu localStorage." };
    try {
      const normalized = normalizeData(data);
      const payload = {
        baseHash: String(baseHash || ""),
        savedAt: new Date().toISOString(),
        publishedHash: (options && options.publishedHash) || null,
        publishedAt: (options && options.publishedAt) || null,
        data: normalized,
      };
      store.setItem(DRAFT_STORAGE_KEY, JSON.stringify(payload));
      return { ok: true, payload };
    } catch (err) {
      return { ok: false, error: `Không thể lưu bản nháp cục bộ: ${err.message}` };
    }
  }

  function clearDraft(storage) {
    const store = storage || getStorageSafe("local");
    if (!store) return;
    try {
      store.removeItem(DRAFT_STORAGE_KEY);
    } catch (_) {
      // ignore
    }
  }

  /**
   * Quyết định dữ liệu hoạt động dựa trên file data.js hiện tại và bản nháp localStorage.
   * - Nếu data.js đã khớp hoàn toàn với bản đã xuất bản -> tự động dọn draft cũ và dùng data.js.
   * - Nếu draft được tạo từ đúng phiên bản data.js hiện tại -> áp dụng draft.
   * - Nếu data.js trên server đã thay đổi khác baseHash của draft -> đánh dấu hasStaleDraft=true
   *   (trang tra cứu sẽ dùng data.js mới; trang admin sẽ báo người dùng chọn).
   */
  function resolveActiveData(fileData, storage) {
    const cleanFileData = normalizeData(fileData);
    const fileHash = computeDataHash(cleanFileData);
    const draft = readDraft(storage);

    if (!draft) {
      return {
        data: cleanFileData,
        fileData: cleanFileData,
        fileHash,
        source: "file",
        savedAt: null,
        publishedPending: false,
        hasStaleDraft: false,
        staleDraft: null,
      };
    }

    const draftHash = computeDataHash(draft.data);

    // File trên server đã cập nhật khớp với bản nháp (hoặc bản vừa xuất bản)
    if (draftHash === fileHash) {
      clearDraft(storage);
      return {
        data: cleanFileData,
        fileData: cleanFileData,
        fileHash,
        source: "file",
        savedAt: null,
        publishedPending: false,
        hasStaleDraft: false,
        staleDraft: null,
      };
    }

    // Bản nháp dựa trên đúng bản data.js hiện tại
    if (draft.baseHash === fileHash) {
      const publishedPending = Boolean(draft.publishedHash && draft.publishedHash === draftHash);
      return {
        data: draft.data,
        fileData: cleanFileData,
        fileHash,
        source: publishedPending ? "published_pending" : "draft",
        savedAt: draft.savedAt,
        publishedAt: draft.publishedAt,
        publishedPending,
        hasStaleDraft: false,
        staleDraft: null,
      };
    }

    // data.js trên server đã thay đổi so với lúc tạo draft
    return {
      data: cleanFileData,
      fileData: cleanFileData,
      fileHash,
      source: "file",
      savedAt: null,
      publishedPending: false,
      hasStaleDraft: true,
      staleDraft: draft,
    };
  }

  // ==================== GITHUB CONTENTS API ====================

  function mapGithubError(status, apiMessage) {
    const detail = apiMessage ? ` (${apiMessage})` : "";
    if (status === 401) {
      return `Token GitHub không hợp lệ hoặc đã hết hạn${detail}. Vui lòng kiểm tra lại Personal Access Token.`;
    }
    if (status === 403) {
      return `Token không có quyền ghi vào repository${detail}. Hãy cấp quyền Contents: Read and write.`;
    }
    if (status === 404) {
      return `Không tìm thấy repository, nhánh hoặc file đích trên GitHub${detail}.`;
    }
    if (status === 409 || status === 422) {
      return `Xung đột phiên bản: file data.js trên GitHub vừa có thay đổi mới${detail}. Hãy bấm "Tải mới nhất từ GitHub" hoặc thử xuất bản lại.`;
    }
    return `Lỗi GitHub API (HTTP ${status})${detail}.`;
  }

  function encodePathSegments(filePath) {
    return String(filePath || "data.js")
      .split("/")
      .map((s) => encodeURIComponent(s))
      .join("/");
  }

  async function githubFetchFile({ owner, repo, branch, path, token, fetchImpl }) {
    const doFetch = fetchImpl || globalThis.fetch;
    if (typeof doFetch !== "function") {
      return { ok: false, error: "Trình duyệt không hỗ trợ Fetch API." };
    }
    const cleanOwner = String(owner || "").trim();
    const cleanRepo = String(repo || "").trim();
    const cleanBranch = String(branch || "main").trim();
    const cleanPath = String(path || "data.js").trim().replace(/^\/+/, "");
    if (!cleanOwner || !cleanRepo || !cleanPath) {
      return { ok: false, error: "Vui lòng nhập đầy đủ Owner, Repo và đường dẫn file." };
    }

    const url = `https://api.github.com/repos/${encodeURIComponent(cleanOwner)}/${encodeURIComponent(
      cleanRepo
    )}/contents/${encodePathSegments(cleanPath)}?ref=${encodeURIComponent(cleanBranch)}`;

    const headers = {
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28",
    };
    if (token && String(token).trim()) {
      headers.Authorization = `Bearer ${String(token).trim()}`;
    }

    try {
      const resp = await doFetch(url, { method: "GET", headers, cache: "no-store" });
      const body = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        return { ok: false, status: resp.status, error: mapGithubError(resp.status, body && body.message) };
      }
      if (!body || Array.isArray(body) || (body.type && body.type !== "file") || !body.sha) {
        return { ok: false, error: "Đường dẫn đích trên GitHub không phải là một file hợp lệ (có thể là thư mục)." };
      }
      if (body.encoding === "none" && !body.content) {
        return { ok: false, error: "File trên GitHub vượt quá giới hạn 1MB của Contents API." };
      }
      const content = body.content ? base64ToUtf8(body.content) : "";
      return {
        ok: true,
        sha: String(body.sha),
        content,
        htmlUrl: body.html_url || null,
      };
    } catch (err) {
      return { ok: false, error: `Không thể kết nối GitHub: ${err.message}` };
    }
  }

  async function githubPublishFile({ owner, repo, branch, path, token, content, message, sha, fetchImpl }) {
    const doFetch = fetchImpl || globalThis.fetch;
    if (typeof doFetch !== "function") {
      return { ok: false, error: "Trình duyệt không hỗ trợ Fetch API." };
    }
    const cleanOwner = String(owner || "").trim();
    const cleanRepo = String(repo || "").trim();
    const cleanBranch = String(branch || "main").trim();
    const cleanPath = String(path || "data.js").trim().replace(/^\/+/, "");
    if (!cleanOwner || !cleanRepo || !cleanPath) {
      return { ok: false, error: "Vui lòng nhập đầy đủ Owner, Repo và đường dẫn file." };
    }
    const cleanToken = String(token || "").trim();
    if (!cleanToken) {
      return { ok: false, error: "Vui lòng nhập GitHub Personal Access Token để xuất bản." };
    }

    let currentSha = sha;
    if (!currentSha) {
      const fetched = await githubFetchFile({
        owner: cleanOwner,
        repo: cleanRepo,
        branch: cleanBranch,
        path: cleanPath,
        token: cleanToken,
        fetchImpl: doFetch,
      });
      if (!fetched.ok) {
        return fetched;
      }
      currentSha = fetched.sha;
    }

    const url = `https://api.github.com/repos/${encodeURIComponent(cleanOwner)}/${encodeURIComponent(
      cleanRepo
    )}/contents/${encodePathSegments(cleanPath)}`;

    const payload = {
      message: String(message || "Cập nhật bảng điểm học phần").trim(),
      content: utf8ToBase64(content),
      branch: cleanBranch,
      sha: currentSha,
    };

    try {
      const resp = await doFetch(url, {
        method: "PUT",
        headers: {
          Accept: "application/vnd.github+json",
          Authorization: `Bearer ${cleanToken}`,
          "Content-Type": "application/json",
          "X-GitHub-Api-Version": "2022-11-28",
        },
        body: JSON.stringify(payload),
      });
      const body = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        return { ok: false, status: resp.status, error: mapGithubError(resp.status, body && body.message) };
      }
      return {
        ok: true,
        sha: body && body.content ? body.content.sha : null,
        commitSha: body && body.commit ? body.commit.sha : null,
        commitUrl: body && body.commit ? body.commit.html_url : null,
      };
    } catch (err) {
      return { ok: false, error: `Lỗi kết nối khi xuất bản lên GitHub: ${err.message}` };
    }
  }

  return {
    DRAFT_STORAGE_KEY,
    GITHUB_CONFIG_KEY,
    GITHUB_TOKEN_SESSION_KEY,
    GITHUB_TOKEN_LOCAL_KEY,
    DEFAULT_GITHUB_CONFIG,

    hasOwn,
    isValidUnitKey,
    escapeHtml,
    normalizeText,
    normalizeStrict,
    cloneData,
    formatScore,
    formatCredit,
    formatGpa,
    getTier,
    parseScore,
    parseCredit,

    calculateStudentGpa,
    calculateUnitTotalCredits,
    normalizeAliases,
    recalculateUnit,
    recalculateData,
    normalizeData,
    validateDataSchema,
    computeDataHash,

    updateMeta,
    addUnit,
    updateUnit,
    deleteUnit,
    addStudent,
    bulkAddStudents,
    updateStudent,
    setStudentScore,
    moveStudentToUnit,
    deleteStudent,
    addPrimarySubject,
    updatePrimarySubject,
    updateAllPrimarySubjects,
    movePrimarySubject,
    deletePrimarySubject,
    addSecondarySubject,
    updateSecondarySubject,
    updateAllSecondarySubjects,
    moveSecondarySubject,
    deleteSecondarySubject,

    parseBulkScores,
    applyBulkScores,
    computeUnitStats,

    serializeDataJs,
    parseImportedFile,
    exportUnitCsv,
    utf8ToBase64,
    base64ToUtf8,

    getStorageSafe,
    readDraft,
    saveDraft,
    clearDraft,
    resolveActiveData,

    githubFetchFile,
    githubPublishFile,
  };
});