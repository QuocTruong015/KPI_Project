import pkg from "xlsx";
const XLSX = pkg;

// robust number parsing shared across functions
const parseNumber = (v) => {
  if (v === null || v === undefined) return NaN;
  let s = String(v).trim();
  if (s === "") return NaN;
  const isParen = /^\(.*\)$/.test(s);
  if (isParen) s = s.replace(/^\(|\)$/g, "");
  s = s.replace(/[^0-9,\.\-]/g, "");

  const lastDot = s.lastIndexOf('.');
  const lastComma = s.lastIndexOf(',');
  if (lastDot !== -1 && lastComma !== -1) {
    if (lastComma > lastDot) {
      s = s.replace(/\./g, '');
      s = s.replace(/,/g, '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (lastComma !== -1 && lastDot === -1) {
    const parts = s.split(',');
    const last = parts[parts.length - 1];
    if (parts.length > 1 && last.length === 3) {
      s = parts.join('');
    } else {
      s = s.replace(/,/g, '.');
    }
  } else {
    s = s.replace(/,/g, '');
  }

  const n = Number(s);
  if (isNaN(n)) return NaN;
  return isParen ? -Math.abs(n) : n;
};

/**
 * Đọc file KPI Target → tìm dòng theo Month, Position, và mô tả KPI (nếu có)
 * @param {string} filePath - Đường dẫn file Excel KPI
 * @param {string} position - Vị trí nhân viên (ví dụ "Service Staff")
 * @returns {number} Tổng Target của các dòng phù hợp
 */
export const readKpiTarget = (filePath, position = "Service Staff") => {
  const workbook = XLSX.readFile(filePath, { cellFormula: false });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  // 🔹 Lấy tháng trước hiện tại (VD: nếu đang là Oct 2025 → lấy Sep 2025)
  const now = new Date();
  const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const monthNames = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
  ];
  const targetMonth = `${monthNames[lastMonth.getMonth()]}-${lastMonth.getFullYear()}`; // VD: Sep-2025

  let totalTarget = 0;

  jsonData.forEach((row, index) => {
    if (index === 0) console.log("🧩 Keys trong file Excel:", Object.keys(row));

    // ✅ Đọc đúng theo cột thật trong Excel
    const monthValRaw = String(row["Month"] || "").trim();
    // Some files have typo in header: try both keys
    const desc = String(row["KPI Desciption"] || row["KPI Description"] || "").toLowerCase();
    const pos = String(row["Position"] || "").toLowerCase();
    const targetCell = row["Target (100%)"] ?? row["Target"] ?? row["Target(100%)"] ?? "";

    // normalize month values to format like 'sep-2025' for robust matching
    const normalizeMonth = (s) => {
      const txt = String(s || "").trim();
      if (!txt) return "";
      // try forms like 'Sep-2025' or 'September 2025'
      const m1 = txt.match(/([A-Za-z]{3,9})[\s\-\/]+(\d{4})/);
      if (m1) {
        const mon = m1[1].slice(0,3).toLowerCase();
        const yr = m1[2];
        return `${mon}-${yr}`;
      }
      // try forms like '09/2025' or '9-2025'
      const m2 = txt.match(/^(\d{1,2})[\/\-](\d{4})$/);
      if (m2) {
        const mm = Number(m2[1]);
        const yr = m2[2];
        const months = ["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"];
        if (mm >= 1 && mm <= 12) return `${months[mm - 1]}-${yr}`;
      }
      // fallback: lowercase trimmed
      return txt.toLowerCase();
    };

    const monthVal = normalizeMonth(monthValRaw);
    const targetMonthNormalized = targetMonth.toLowerCase();

    // Điều kiện lọc
    const matchMonth = monthVal === targetMonthNormalized;
    const matchPos = pos === position.toLowerCase();

    // Nếu cột mô tả trống hoàn toàn → cho phép bỏ qua desc
    const matchDesc =
      desc === "" ||
      desc.includes("toàn bộ mảng dịch vụ") ;

    const parsedTarget = parseNumber(targetCell);

    if (matchMonth && matchPos && matchDesc && !isNaN(parsedTarget)) {
      console.log(`--> Matched row. Adding target ${parsedTarget}`);
      totalTarget += parsedTarget;
    } else {
      // debug output to help find why rows are not matched
      if (!matchMonth) console.log("  - Month did not match:", monthValRaw, "->", monthVal, "(expected:", targetMonth, ")");
      if (!matchPos) console.log("  - Position did not match:", pos, "(expected:", position.toLowerCase(), ")");
      if (!matchDesc) console.log("  - Description did not match keywords:", desc);
      if (isNaN(parsedTarget)) console.log("  - Target value unparsable:", targetCell);
    }
  });

  console.log(`✅ Tổng target tìm được: ${totalTarget}`);
  return Number(totalTarget.toFixed(2));
};

/**
 * Đọc KPI target cho KPI2: mô tả có dạng 'Tổng lợi nhuận gộp tháng <M> ... trong 3 tháng <m-3,m-2,m-1>'
 * @param {string} filePath
 * @param {string} position
 */
export const readKpiTargetKPI2 = (filePath, position = "Service Staff") => {
  const workbook = XLSX.readFile(filePath, { cellFormula: false });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  const now = new Date();
  const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const monthNum = lastMonth.getMonth() + 1; // 1-12
  const year = lastMonth.getFullYear();
  const monthNames = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const monthShort = monthNames[lastMonth.getMonth()].toLowerCase(); // 'sep'

  const normalizeText = (s) =>
    String(s || "").toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();

  let total = 0;
  jsonData.forEach((row) => {
    const descRaw = String(row['KPI Description'] || row['KPI Desciption'] || '');
    const pos = String(row['Position'] || '').toLowerCase();
    const targetCell = row['Target (100%)'] ?? row['Target'] ?? row['Target(100%)'] ?? '';

    const desc = normalizeText(descRaw);
    const matchPos = pos === position.toLowerCase();

    // keywords: 'tong loi nhuan gop' and month presence: either month number 'thang 9' or month short 'sep' or 'sep-2025'
    const keywords = ['tong loi nhuan gop', 'loi nhuan gop', 'total gross profit'];
    const hasKeyword = keywords.some(k => desc.includes(k));

    const monthPatterns = [
      `thang ${monthNum}`,
      `thang ${String(monthNum).padStart(2,'0')}`,
      monthShort,
      `${monthShort}-${year}`,
      `${monthNum}-${year}`,
      `${monthNum}/${year}`
    ];
    const hasMonth = monthPatterns.some(p => desc.includes(p));

    const parsed = parseNumber(targetCell);
    if (hasKeyword && hasMonth && matchPos && !isNaN(parsed)) {
      total += parsed;
    }
  });

  return Number(total.toFixed(2));
};
