/**
 * Excel Generation Module
 * מודול ליצירת קבצי Excel מעוצבים
 */
import ExcelJS from 'exceljs';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_DIR = path.join(__dirname, '..', 'output');

// וידוא שתיקיית הפלט קיימת
if (!fs.existsSync(OUTPUT_DIR)) {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
}

/**
 * ניקוי שם קובץ
 */
function sanitizeFilename(name) {
  return name.replace(/[^\u0590-\u05FFa-zA-Z0-9._\s-]/g, '_');
}

/**
 * פענוח HTML entities
 */
function decodeHtmlEntities(text) {
  if (typeof text !== 'string') return text;
  const entities = {
    '&amp;': '&',
    '&lt;': '<',
    '&gt;': '>',
    '&quot;': '"',
    '&#39;': "'",
    '&nbsp;': ' ',
    '&ndash;': '-',
    '&mdash;': '--',
    '&lsquo;': "'",
    '&rsquo;': "'",
    '&ldquo;': '"',
    '&rdquo;': '"',
    '&hellip;': '...'
  };
  let decoded = text;
  for (const [entity, char] of Object.entries(entities)) {
    decoded = decoded.replace(new RegExp(entity, 'g'), char);
  }
  decoded = decoded.replace(/&#(\d+);/g, (match, dec) => String.fromCharCode(dec));
  decoded = decoded.replace(/&#x([0-9a-fA-F]+);/g, (match, hex) => String.fromCharCode(parseInt(hex, 16)));
  return decoded;
}

/**
 * יצירת קובץ Excel מנתונים
 * @param {string} title - כותרת הדוח ושם הקובץ
 * @param {Array} data - מערך אובייקטים (נתונים)
 * @param {Object} options - אפשרויות נוספות
 */
export async function createExcelReport(title, data, options = {}) {
  const workbook = new ExcelJS.Workbook();

  // מידע על הקובץ
  workbook.creator = 'Scraper Agent';
  workbook.created = new Date();
  workbook.modified = new Date();

  // יצירת שם גיליון מקוצר (Excel מגביל ל-31 תווים)
  const sheetName = title.slice(0, 31).replace(/[\\/*?:\[\]]/g, '_');

  // יצירת גיליון
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ rightToLeft: true }], // RTL לעברית
    properties: { defaultRowHeight: 20 }
  });

  // טיפול בנתונים ריקים
  if (!Array.isArray(data) || data.length === 0) {
    worksheet.addRow(['אין נתונים להצגה']);
    worksheet.getCell('A1').font = { bold: true, size: 14 };

    const filename = sanitizeFilename(`${title}_${Date.now()}.xlsx`);
    const filepath = path.join(OUTPUT_DIR, filename);
    await workbook.xlsx.writeFile(filepath);

    return {
      success: true,
      filename,
      filepath,
      records: 0,
      message: 'נוצר קובץ ריק - אין נתונים'
    };
  }

  // סינון עמודות פנימיות
  const allKeys = Object.keys(data[0]);
  const hiddenPatterns = ['_link', '_detailLink', '_dataAvailable', '_instruction', '_notice'];
  const visibleKeys = allKeys.filter(key =>
    !hiddenPatterns.some(pattern => key.includes(pattern))
  );

  // צבעים לעיצוב
  const colors = {
    headerBg: '1E40AF',    // כחול כהה
    headerText: 'FFFFFF',   // לבן
    altRowBg: 'F1F5F9',    // אפור בהיר
    borderColor: 'E5E7EB'   // גבול אפור
  };

  // הגדרת עמודות
  worksheet.columns = visibleKeys.map((key, idx) => ({
    header: decodeHtmlEntities(key),
    key: key,
    width: Math.max(decodeHtmlEntities(key).length + 5, 15)
  }));

  // עיצוב שורת כותרות
  const headerRow = worksheet.getRow(1);
  headerRow.height = 28;
  headerRow.eachCell((cell, colNumber) => {
    cell.font = {
      bold: true,
      color: { argb: colors.headerText },
      size: 11
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: colors.headerBg }
    };
    cell.alignment = {
      horizontal: 'center',
      vertical: 'middle',
      wrapText: true
    };
    cell.border = {
      top: { style: 'thin', color: { argb: colors.borderColor } },
      left: { style: 'thin', color: { argb: colors.borderColor } },
      bottom: { style: 'thin', color: { argb: colors.borderColor } },
      right: { style: 'thin', color: { argb: colors.borderColor } }
    };
  });

  // הקפאת שורת כותרות
  worksheet.views = [
    { state: 'frozen', ySplit: 1, rightToLeft: true }
  ];

  // הוספת נתונים
  data.forEach((row, idx) => {
    const rowData = {};
    visibleKeys.forEach(key => {
      let value = row[key];
      // המרת אובייקטים למחרוזות
      if (typeof value === 'object' && value !== null) {
        value = JSON.stringify(value);
      }
      // פענוח HTML entities
      if (typeof value === 'string') {
        value = decodeHtmlEntities(value);
      }
      rowData[key] = value ?? '';
    });

    const excelRow = worksheet.addRow(rowData);
    excelRow.height = 22;

    // עיצוב שורות
    excelRow.eachCell((cell, colNumber) => {
      // צבע רקע מתחלף
      if (idx % 2 === 1) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: colors.altRowBg }
        };
      }

      // יישור לימין (RTL)
      cell.alignment = {
        horizontal: 'right',
        vertical: 'middle',
        wrapText: true
      };

      // גבולות
      cell.border = {
        top: { style: 'thin', color: { argb: colors.borderColor } },
        left: { style: 'thin', color: { argb: colors.borderColor } },
        bottom: { style: 'thin', color: { argb: colors.borderColor } },
        right: { style: 'thin', color: { argb: colors.borderColor } }
      };

      // פונט
      cell.font = { size: 10 };
    });
  });

  // התאמת רוחב עמודות אוטומטית
  worksheet.columns.forEach((column, i) => {
    let maxLength = column.header ? column.header.length : 10;

    // בדיקת אורך תוכן בכל שורה
    data.forEach(row => {
      const value = row[visibleKeys[i]];
      if (value) {
        const cellLength = String(value).length;
        if (cellLength > maxLength) {
          maxLength = cellLength;
        }
      }
    });

    // הגבלת רוחב מקסימלי
    column.width = Math.min(maxLength + 2, 50);
  });

  // שורה ריקה לפני הסיכום
  worksheet.addRow([]);

  // שורת סיכום
  const summaryRow = worksheet.addRow([
    `סה"כ: ${data.length} רשומות | נוצר: ${new Date().toLocaleString('he-IL')}`
  ]);
  summaryRow.getCell(1).font = {
    italic: true,
    size: 9,
    color: { argb: '6B7280' }
  };

  // מיזוג תאי הסיכום
  if (visibleKeys.length > 1) {
    worksheet.mergeCells(summaryRow.number, 1, summaryRow.number, Math.min(visibleKeys.length, 5));
  }

  // שמירת הקובץ
  const filename = sanitizeFilename(`${title}_${Date.now()}.xlsx`);
  const filepath = path.join(OUTPUT_DIR, filename);
  await workbook.xlsx.writeFile(filepath);

  return {
    success: true,
    filename,
    filepath,
    records: data.length,
    columns: visibleKeys.length
  };
}

/**
 * יצירת Excel מ-CSV
 * @param {string} title - כותרת
 * @param {string} csvContent - תוכן CSV
 */
export async function createExcelFromCSV(title, csvContent) {
  // פרסור CSV פשוט
  const lines = csvContent.split('\n').filter(line => line.trim());
  if (lines.length === 0) {
    return createExcelReport(title, []);
  }

  const headers = lines[0].split(',').map(h => h.trim().replace(/^"|"$/g, ''));
  const data = [];

  for (let i = 1; i < lines.length; i++) {
    const values = lines[i].split(',').map(v => v.trim().replace(/^"|"$/g, ''));
    const row = {};
    headers.forEach((header, idx) => {
      row[header] = values[idx] || '';
    });
    data.push(row);
  }

  return createExcelReport(title, data);
}

export { OUTPUT_DIR, sanitizeFilename, decodeHtmlEntities };
