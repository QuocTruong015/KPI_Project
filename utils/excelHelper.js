import pkg from "xlsx";
const XLSX = pkg;

/**
 * Đọc sheet SUMMARY → tìm cột có "Total Gross Profit" → lấy giá trị cuối cùng khác 0
 * @param {string} filePath - Đường dẫn file Excel
 * @returns {{sheet: string, column: string|null, lastProfit: number, found: boolean}}
 */
export const readAndSumGrossProfit = (filePath) => {
  const workbook = XLSX.readFile(filePath, { cellFormula: false });
  const sheetName = "SUMMARY";
  const sheet = workbook.Sheets[sheetName];

  if (!sheet) {
    return { sheet: sheetName, found: false, column: null, lastProfit: 0, error: "Không tìm thấy sheet SUMMARY" };
  }

  let found = false;
  let profitColumn = null;
  let startRow = null;
  let lastProfitValue = 0;

  // 🔍 Bước 1: tìm ô chứa "Total Gross Profit"
  for (const cellAddress in sheet) {
    if (cellAddress[0] === "!") continue; // bỏ metadata
    const cellValue = String(sheet[cellAddress].v || "").toLowerCase();

    if (cellValue.includes("total gross profit")) {
      found = true;
      profitColumn = cellAddress.replace(/[0-9]/g, ""); // lấy tên cột (VD: "AC")
      startRow = parseInt(cellAddress.replace(/[^0-9]/g, ""));
      break;
    }
  }

  // 🔍 Bước 2: duyệt bên dưới cột để tìm giá trị cuối cùng khác 0
  if (found && profitColumn) {
    let lastValidValue = null;

    for (let r = startRow + 1; r < startRow + 2000; r++) {
      const cellRef = `${profitColumn}${r}`;
      const cell = sheet[cellRef];
      if (!cell) continue;

      const val = parseFloat(String(cell.v).replace(/[^0-9.\-]/g, ""));
      if (!isNaN(val) && val !== 0) {
        lastValidValue = val; // lưu lại giá trị cuối khác 0
      }
    }

    if (lastValidValue !== null) {
      lastProfitValue = lastValidValue;
    }
  }

  return {
    sheet: sheetName,
    found,
    column: profitColumn,
    lastProfit: Number(lastProfitValue.toFixed(2)),
  };
};
