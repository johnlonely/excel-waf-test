const multipart = require("parse-multipart");
const ExcelJS = require("exceljs");

module.exports = async function (context, req) {
  try {
    const contentType = req.headers["content-type"];

    if (!contentType || !contentType.includes("multipart/form-data")) {
      context.res = { status: 400, body: "Expected multipart/form-data" };
      return;
    }

    // Extract file data from multipart body
    const boundary = multipart.getBoundary(contentType);
    const parts = multipart.Parse(req.body, boundary);
    const file = parts.find(p => p.filename);

    if (!file) {
      context.res = { status: 400, body: "No file uploaded" };
      return;
    }

    // Load Excel file from memory buffer
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(file.data);

    // WAF pattern detection
    const wafPatterns = [
      /<script>/i,
      /drop\s+table/i,
      /union\s+select/i,
      /--/i,
      /alert\(/i
    ];

    const suspiciousCells = [];
    workbook.eachSheet((sheet) => {
      sheet.eachRow((row, rowIndex) => {
        row.eachCell((cell, colIndex) => {
          const value = cell.text || "";
          if (typeof value === "string" && wafPatterns.some(p => p.test(value))) {
            suspiciousCells.push({
              sheet: sheet.name,
              row: rowIndex,
              col: colIndex,
              value
            });
          }
        });
      });
    });

    context.res = {
      status: 200,
      body: JSON.stringify({
        message: "Scan complete",
        suspiciousCells
      }),
      headers: { "Content-Type": "application/json" }
    };
  } catch (err) {
    context.res = {
      status: 500,
      body: JSON.stringify({ error: err.message }),
      headers: { "Content-Type": "application/json" }
    };
  }
};
