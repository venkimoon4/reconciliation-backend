const _ = require("lodash");
const excelJs = require("exceljs");

const reconciliateExcelFiles = async (req, res) => {
  try {
    const workbook1 = new excelJs.Workbook();
    await workbook1.xlsx.readFile("./documents/document-1.xlsx");
    const worksheet1 = workbook1.getWorksheet(1);

    const workbook2 = new excelJs.Workbook();
    await workbook2.xlsx.readFile("./documents/document-2.xlsx");
    const worksheet2 = workbook2.getWorksheet(1);

    const map1 = new Map();
    const map2 = new Map();

    worksheet1.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        const record = {
          utrNumber: normalize(row.getCell(1).value) || "",
          transactionId: normalize(row.getCell(2).value) || "",
          amount: normalize(row.getCell(3).value) || "",
        };
        if (!map1.has(record.utrNumber)) {
          map1.set(record.utrNumber, []);
        }
        map1.get(record.utrNumber).push(record);
      }
    });

    worksheet2.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        const record = {
          utrNumber: normalize(row.getCell(1).value) || "",
          transactionId: normalize(row.getCell(2).value) || "",
          amount: normalize(row.getCell(3).value) || "",
        };
        if (!map2.has(record.utrNumber)) {
          map2.set(record.utrNumber, []);
        }
        map2.get(record.utrNumber).push(record);
      }
    });

    const fileOneNonMatches = [];
    const fileTwoNonMatches = [];
    const amountMisMatch = [];
    const duplicatesInFile1 = [];
    const duplicatesInFile2 = [];

    for (let [key, values] of map1) {
      if (!map2.has(key)) {
        fileOneNonMatches.push(...values.map((div) => div.utrNumber));
      } else {
        const records = map2.get(key);
        const set = new Set(
          records.map(
            (div) => `${div.utrNumber}|${div.transactionId}|${div.amount}`,
          ),
        );
        for (let value of values) {
          const keyString = `${value.utrNumber}|${value.transactionId}|${value.amount}`;
          if (!set.has(keyString)) {
            amountMisMatch.push({
              key: key,
              records: records,
            });
          }
        }
      }
      if (values.length > 1) {
        duplicatesInFile1.push({
          key,
          count: values.length,
        });
      }
    }

    for (let [key, values] of map2) {
      if (!map1.has(key)) {
        fileTwoNonMatches.push(...values.map((div) => div.utrNumber));
      }
      if (values.length > 1) {
        duplicatesInFile2.push({
          key,
          count: values.length,
        });
      }
    }

    return res.status(200).json({
      fileOneNonMatches,
      fileTwoNonMatches,
      amountMisMatch,
      duplicatesInFile1,
      duplicatesInFile2,
    });
  } catch (error) {
    return res.status(400).json({ message: error.message });
  }
};

module.exports = {
  reconciliateExcelFiles,
};

const normalize = (val) => {
  if (val === null || val === undefined) return "";
  if (typeof val === "object" && val.result !== undefined)
    return String(val.result).trim();
  return String(val).trim();
};
