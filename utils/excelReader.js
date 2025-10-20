import pkg from "xlsx";
const XLSX = pkg;

/**
 * Read specified sheets from an Excel file and return JSON objects per sheet
 * @param {string} filePath
 * @param {Array<string>} allowedSheets - optional list of sheet names to read
 * @returns {Object<string, Array<Object>>}
 */
export const readExcelData = (filePath, allowedSheets = []) => {
  const workbook = XLSX.readFile(filePath);
  const sheetsData = {};

  workbook.SheetNames.forEach((sheetName) => {
    if (allowedSheets.length === 0 || allowedSheets.includes(sheetName)) {
      const sheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      sheetsData[sheetName] = jsonData;
    }
  });

  return sheetsData;
};

/**
 * Read a sheet as rows (array of arrays). Useful when sheet has multiple header rows.
 * @param {string} filePath
 * @param {string|null} sheetName - optional, if omitted uses first sheet
 * @returns {Array<Array<any>>}
 */
export const readExcelRows = (filePath, sheetName = null) => {
  const workbook = XLSX.readFile(filePath);
  const targetSheet = sheetName || workbook.SheetNames[0];
  const sheet = workbook.Sheets[targetSheet];
  if (!sheet) return [];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  return rows;
};

export default XLSX;
