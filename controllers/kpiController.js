export const calculateServiceStaffKPI1 = async (req, res) => {
  try {
    const { profitFile, targetFile } = req.files || {};
    console.log("Uploaded files keys:", Object.keys(req.files || {}));

    if (!profitFile || !targetFile) {
      const missing = [];
      if (!profitFile) missing.push("profitFile");
      if (!targetFile) missing.push("targetFile");
      return res.status(400).json({ message: "Thiếu file upload", missing, received: Object.keys(req.files || {}) });
    }

    // --- 1️⃣ Lấy tổng Profit ---
  const { readAndSumGrossProfit } = await import(new URL("../utils/excelHelper.js", import.meta.url));
    const profitResult = readAndSumGrossProfit(profitFile[0].path);
    const totalProfit = profitResult.lastProfit;

    // --- 2️⃣ Lấy Target ---
  const { readKpiTarget } = await import(new URL("../utils/kpiTargetReader.js", import.meta.url));
    const totalTarget = readKpiTarget(targetFile[0].path, "Service Staff");
    const { readKpiTargetKPI2 } = await import(new URL("../utils/kpiTargetReader.js", import.meta.url));
    const kpi2Target = readKpiTargetKPI2(targetFile[0].path, "Service Staff");

    // --- 3️⃣ Tính KPI ---
    const kpi1 = totalTarget > 0 ? (totalProfit / totalTarget) * 0.5 : 0;
    console.log(`💰 Total Profit: ${totalProfit}, 🎯 Total Target: ${totalTarget}, 📊 KPI 1: ${kpi1}`);

    // --- 4️⃣ Tính KPI2 từ sheet 'KPI Detail' trong profitFile: tổng profit 3 tháng gần nhất ---
  const { readExcelRows } = await import(new URL("../utils/excelReader.js", import.meta.url));
    const rows = readExcelRows(profitFile[0].path, "KPI Detail");

    if (!rows || rows.length === 0) {
      console.warn("KPI Detail sheet empty or not found in profitFile");
    }

    // helper: find header row that has 'month' and 'profit'
    const findHeaderRow = (rows) => {
      for (let i = 0; i < Math.min(6, rows.length); i++) {
        const row = rows[i] || [];
        const r = row.map((c) => String(c || "").toLowerCase());
        const hasMonth = r.some((cell) => cell.includes("month") || cell.includes("tháng") || cell.includes("mon"));
        const hasProfit = r.some((cell) => cell.includes("profit") || cell.includes("profit") || cell.includes("lợi") || cell.includes("profit"));
        if (hasMonth && hasProfit) return i;
      }
      return 0;
    };

    const headerIdx = findHeaderRow(rows);
    const header = (rows[headerIdx] || []).map((c) => String(c || "").toLowerCase());

    // helper to find a column index by keyword searching multiple possible header rows
    const findColIndex = (keyword) => {
      // search header row first
      for (let i = 0; i < Math.min(6, rows.length); i++) {
        const row = rows[i] || [];
        for (let c = 0; c < row.length; c++) {
          const cell = String(row[c] || "").toLowerCase();
          if (cell.includes(keyword)) return c;
        }
      }
      return -1;
    };

    let monthCol = header.findIndex((h) => h.includes("month"));
    let profitCol = header.findIndex((h) => h.includes("profit"));
    if (monthCol === -1) monthCol = findColIndex("month");
    if (profitCol === -1) profitCol = findColIndex("profit");

    console.log("KPI Detail headerIdx:", headerIdx, "header:", header);
    console.log("Detected monthCol:", monthCol, "profitCol:", profitCol);

    // parse month to comparable key YYYY-MM
    const monthToKey = (txt) => {
      if (!txt) return null;
      const s = String(txt).trim();
      // try 'May-25' or 'May-2025' or 'May 25' or 'May 2025' or '2025-05' or '05/2025'
      const m1 = s.match(/([A-Za-z]{3,9})[\s\-]?(\d{2,4})$/);
      if (m1) {
        const mon = m1[1].slice(0,3).toLowerCase();
        const months = { jan:1, feb:2, mar:3, apr:4, may:5, jun:6, jul:7, aug:8, sep:9, oct:10, nov:11, dec:12 };
        const mm = months[mon];
        let yy = m1[2];
        if (yy.length === 2) yy = Number(yy) > 50 ? '19' + yy : '20' + yy;
        return `${yy}-${String(mm).padStart(2,'0')}`;
      }
      const m2 = s.match(/^(\d{4})[\-\/](\d{1,2})$/);
      if (m2) {
        const yy = m2[1];
        const mm = String(Number(m2[2])).padStart(2,'0');
        return `${yy}-${mm}`;
      }
      const m3 = s.match(/^(\d{1,2})[\-\/](\d{4})$/);
      if (m3) {
        const mm = String(Number(m3[1])).padStart(2,'0');
        const yy = m3[2];
        return `${yy}-${mm}`;
      }
      return null;
    };

    const parseNumber = (v) => {
      if (v === null || v === undefined) return NaN;
      let s = String(v).trim();
      if (s === "") return NaN;
      const isParen = /^\(.*\)$/.test(s);
      // remove surrounding parentheses
      if (isParen) s = s.replace(/^\(|\)$/g, "");
      // remove currency symbols and spaces
      s = s.replace(/[^0-9,\.\-]/g, "");

      // If both separators exist, assume the rightmost separator is the decimal
      const lastDot = s.lastIndexOf('.');
      const lastComma = s.lastIndexOf(',');
      if (lastDot !== -1 && lastComma !== -1) {
        if (lastComma > lastDot) {
          // comma as decimal, dots as thousands
          s = s.replace(/\./g, '');
          s = s.replace(/,/g, '.');
        } else {
          // dot as decimal, commas as thousands
          s = s.replace(/,/g, '');
        }
      } else if (lastComma !== -1 && lastDot === -1) {
        // only comma exists
        const parts = s.split(',');
        const last = parts[parts.length - 1];
        // heuristic: if last part length is 3 and there are multiple parts -> thousands separators
        if (parts.length > 1 && last.length === 3) {
          s = parts.join(''); // remove commas
        } else {
          // treat comma as decimal separator
          s = s.replace(/,/g, '.');
        }
      } else {
        // only dot exists or neither exists: remove commas just in case
        s = s.replace(/,/g, '');
      }

      const n = Number(s);
      if (isNaN(n)) return NaN;
      return isParen ? -Math.abs(n) : n;
    };

    // aggregate profit per month
    const profitByMonth = {};

    // detect multiple month-profit pairs when header repeats blocks
    const pairs = [];
    if (monthCol >= 0 && profitCol >= 0) {
      const diff = profitCol - monthCol;
      // find all month-like columns
      const monthCols = [];
      for (let i = 0; i < header.length; i++) {
        const h = header[i] || "";
        if (h.includes("month") || h.includes("start month") || h.includes("tháng") || h.includes("start")) monthCols.push(i);
      }
      // build pairs using same diff
      monthCols.forEach((mc) => {
        const pc = mc + diff;
        if (pc >= 0 && pc < header.length) {
          const hpc = header[pc] || "";
          if (hpc.includes("profit") || hpc.includes("lợi")) pairs.push([mc, pc]);
        }
      });
      // fallback: if no pairs found, use single detected monthCol/profitCol
      if (pairs.length === 0) pairs.push([monthCol, profitCol]);
    } else {
      // If we couldn't detect monthCol/profitCol, try to find all profit columns and nearest month to left
      const profitCols = [];
      for (let i = 0; i < header.length; i++) {
        const h = header[i] || "";
        if (h.includes("profit") || h.includes("lợi")) profitCols.push(i);
      }
      profitCols.forEach((pc) => {
        // find nearest month header to left within 6 cols
        let found = -1;
        for (let j = pc - 1; j >= Math.max(0, pc - 6); j--) {
          const hj = header[j] || "";
          if (hj.includes("month") || hj.includes("tháng") || hj.includes("start")) { found = j; break; }
        }
        if (found >= 0) pairs.push([found, pc]);
      });
    }

    console.log("Detected month-profit pairs:", pairs);

    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      for (const [mc, pc] of pairs) {
        const mcell = row[mc];
        const pcell = row[pc];
        const key = monthToKey(mcell);
        if (!key) continue;
  const val = parseNumber(pcell);
        if (isNaN(val)) continue;
        profitByMonth[key] = (profitByMonth[key] || 0) + val;
      }
    }

    // Fallback: if nothing found, try scanning each row for any month-like cell and nearest profit to the right
    if (Object.keys(profitByMonth).length === 0) {
      console.warn("No profits aggregated using detected pairs — running fallback scan");
      let foundAny = false;
      for (let r = headerIdx + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        for (let c = 0; c < row.length; c++) {
          const mcell = row[c];
          const key = monthToKey(mcell);
          if (!key) continue;
          // search for profit-like cell to the right within 6 columns
          let val = NaN;
          for (let j = c + 1; j <= Math.min(row.length - 1, c + 6); j++) {
            const candidate = row[j];
            const parsed = parseNumber(candidate);
            if (!isNaN(parsed)) { val = parsed; break; }
          }
          if (!isNaN(val)) {
            profitByMonth[key] = (profitByMonth[key] || 0) + val;
            foundAny = true;
          }
        }
      }
      console.log("Fallback scan result months:", Object.keys(profitByMonth).slice(0,10));
      if (!foundAny) console.warn("Fallback scan did not find any month-profit pairs either");
    }

    // take 3 most recent months
    const monthsSorted = Object.keys(profitByMonth).sort((a,b) => b.localeCompare(a));
    const top3 = monthsSorted.slice(0,3);
    const kpi2 = top3.reduce((s,m)=> s + (profitByMonth[m] || 0), 0);

    console.log(`📈 KPI2 (sum of last 3 months profit):`, { months: top3, kpi2 });

  // KPI2 achievement: compare kpi2 (actual) vs kpi2Target
  const kpi2Achievement = (kpi2/kpi2Target)*0.5; 

    res.json({
      message: "✅ Đã tính KPI thành công",
      data: {
        totalProfit,
        totalTarget1: totalTarget,
        kpi1: Number(kpi1.toFixed(4)),
        l3mTotalprofit: Number(kpi2.toFixed(2)),
        totalTarget2: kpi2Target,
        kpi2: Number(kpi2Achievement.toFixed(4)),
        KPIServiceStaff: Number((kpi1 + kpi2Achievement).toFixed(4)),
      },
    });
  } catch (error) {
    console.error(error);
    res.status(500).json({ message: "Lỗi khi tính KPI 1", error: error.message });
  }
};
