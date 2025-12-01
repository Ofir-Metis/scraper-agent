import OpenAI from 'openai';
import fs from 'fs/promises';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  Header,
  Footer,
  PageNumber,
  NumberFormat,
  HeadingLevel,
  ShadingType,
  VerticalAlign,
  PageBreak
} from 'docx';
import {
  initBrowser,
  closeBrowser,
  navigateToUrl,
  extractContent,
  clickElement,
  fillForm,
  scrollPage,
  takeScreenshot,
  getPageText,
  getPageLinks,
  observePage,
  analyzeFormFields,
  scrapePaginatedResults,
  getDetailFromLink,
  collectDetailsFromLinks,
  OUTPUT_DIR
} from './browser.js';

// Google Drive integration
import {
  searchFiles as gdriveSearchFiles,
  searchFileContent as gdriveSearchContent,
  readFileContent as gdriveReadFile,
  readMultipleFiles as gdriveReadMultiple,
  listFilesInFolder as gdriveListFolder,
  getRecentFiles as gdriveGetRecent,
  isAuthenticated as gdriveIsAuthenticated
} from './gdrive.js';

// Excel generation
import { createExcelReport } from './excel.js';

// Logging system for debugging
const logger = {
  logs: [],

  log(level, category, message, data = null) {
    const entry = {
      timestamp: new Date().toISOString(),
      level,
      category,
      message,
      data
    };
    this.logs.push(entry);

    const prefix = `[${entry.timestamp}] [${level.toUpperCase()}] [${category}]`;
    if (data) {
      console.log(`${prefix} ${message}`, JSON.stringify(data, null, 2));
    } else {
      console.log(`${prefix} ${message}`);
    }
  },

  info(category, message, data) { this.log('info', category, message, data); },
  debug(category, message, data) { this.log('debug', category, message, data); },
  warn(category, message, data) { this.log('warn', category, message, data); },
  error(category, message, data) { this.log('error', category, message, data); },

  getRecentLogs(count = 50) {
    return this.logs.slice(-count);
  },

  clear() {
    this.logs = [];
  }
};

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// מגבלת גודל לתוצאות כלים (בתווים) - כ-30K תווים ≈ 8-10K טוקנים
const MAX_TOOL_RESULT_SIZE = 30000;

// משתנה גלובלי לשמירת נתונים גדולים שנאספו
let collectedLargeData = null;

/**
 * פונקציה לטיפול בתוצאות גדולות - שומרת לזיכרון ומחזירה סיכום
 * תמיד שומרת את הנתונים ל-collectedLargeData לשימוש ב-save_report
 */
async function handleLargeResult(result, toolName) {
  const resultStr = typeof result === 'string' ? result : JSON.stringify(result, null, 2);
  const sizeInChars = resultStr.length;

  logger.info('SIZE', `Tool ${toolName} result size: ${sizeInChars} chars`);

  // פרסר את הנתונים
  let data;
  try {
    data = typeof result === 'string' ? JSON.parse(result) : result;
  } catch {
    // אם לא JSON, החזר כמו שהוא (ללא שמירה)
    if (sizeInChars <= MAX_TOOL_RESULT_SIZE) {
      return resultStr;
    }
    return resultStr.slice(0, MAX_TOOL_RESULT_SIZE) + '\n\n... [נחתך - התוכן גדול מדי]';
  }

  // תמיד שמור את הנתונים בזיכרון לשימוש ב-save_report
  // זה מאפשר לסוכן להשתמש ב-_USE_COLLECTED_DATA_ גם אם התוצאה קטנה
  collectedLargeData = data;
  logger.info('SIZE', `Data stored in collectedLargeData`, {
    resultsCount: data.results?.length || 0,
    hasResults: !!data.results
  });

  // אם התוצאה קטנה מספיק, החזר את כל הנתונים
  if (sizeInChars <= MAX_TOOL_RESULT_SIZE) {
    // עדיין מחזירים את התוצאה המלאה, אבל עם הערה שניתן להשתמש ב-_USE_COLLECTED_DATA_
    const response = {
      ...data,
      _dataAvailable: true,
      _instruction: data.results?.length > 0
        ? `נאספו ${data.results.length} רשומות. כדי ליצור דוח מעוצב, השתמש ב-save_report עם content="_USE_COLLECTED_DATA_"`
        : null
    };
    return JSON.stringify(response, null, 2);
  }

  logger.warn('SIZE', `Result too large (${sizeInChars} chars), returning summary only`);

  // צור סיכום לתוצאות גדולות
  let summary = {
    _notice: 'הנתונים נשמרו - השתמש ב-save_report כדי ליצור דוח עם כל הנתונים',
    _dataAvailable: true,
    totalResults: data.totalResults || data.results?.length || 'לא ידוע',
    totalPages: data.totalPages || 'לא ידוע',
    detailsCollected: data.detailsCollected || 0
  };

  // הוסף דוגמה של 3 רשומות ראשונות
  if (data.results && Array.isArray(data.results) && data.results.length > 0) {
    summary.sampleRecords = data.results.slice(0, 3);
    summary.allFields = Object.keys(data.results[0]);
    summary._instruction = `נאספו ${data.results.length} רשומות. כדי ליצור דוח עם כל הנתונים, קרא ל-save_report עם content="_USE_COLLECTED_DATA_"`;
  }

  return JSON.stringify(summary, null, 2);
}

// Define tools in OpenAI format - Hebrew descriptions
const tools = [
  {
    type: 'function',
    function: {
      name: 'navigate_to_url',
      description: 'ניווט לכתובת URL של אתר. השתמש בזה כדי לפתוח דף אינטרנט.',
      parameters: {
        type: 'object',
        properties: {
          url: {
            type: 'string',
            description: 'כתובת האתר לניווט (לדוגמה: https://example.co.il)'
          }
        },
        required: ['url']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'extract_content',
      description: 'חילוץ מידע ספציפי מהדף הנוכחי באמצעות AI. תאר מה אתה מחפש בשפה טבעית.',
      parameters: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'תיאור המידע שרוצים לחלץ (לדוגמה: "כל המחירים והשמות של המוצרים")'
          },
          format: {
            type: 'string',
            enum: ['text', 'json'],
            description: 'פורמט הפלט - text או json'
          }
        },
        required: ['query']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'click_element',
      description: 'לחיצה על אלמנט בדף. תאר את האלמנט בשפה טבעית.',
      parameters: {
        type: 'object',
        properties: {
          description: {
            type: 'string',
            description: 'תיאור האלמנט ללחיצה (לדוגמה: "כפתור הוסף לסל", "הקישור לעמוד הבא")'
          }
        },
        required: ['description']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'fill_form',
      description: 'מילוי שדה בטופס',
      parameters: {
        type: 'object',
        properties: {
          field: {
            type: 'string',
            description: 'תיאור השדה (לדוגמה: "שדה החיפוש", "תיבת האימייל")'
          },
          value: {
            type: 'string',
            description: 'הערך להזנה'
          }
        },
        required: ['field', 'value']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'scroll_page',
      description: 'גלילה בדף כדי לראות יותר תוכן',
      parameters: {
        type: 'object',
        properties: {
          direction: {
            type: 'string',
            enum: ['up', 'down'],
            description: 'כיוון הגלילה - up (למעלה) או down (למטה)'
          }
        },
        required: ['direction']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'take_screenshot',
      description: 'צילום מסך של הדף הנוכחי',
      parameters: {
        type: 'object',
        properties: {
          filename: {
            type: 'string',
            description: 'שם הקובץ לשמירה (אופציונלי)'
          }
        }
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'get_page_text',
      description: 'קבלת כל הטקסט הגלוי בדף הנוכחי',
      parameters: {
        type: 'object',
        properties: {}
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'get_page_links',
      description: 'קבלת כל הקישורים בדף הנוכחי',
      parameters: {
        type: 'object',
        properties: {}
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'observe_page',
      description: 'התבוננות בדף כדי להבין מה יש בו - שימושי לפני שמחליטים מה לעשות',
      parameters: {
        type: 'object',
        properties: {}
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'save_report',
      description: 'שמירת דוח כקובץ Word (DOCX). השתמש בכלי הזה רק כאשר המשתמש מבקש במפורש לשמור דוח או קובץ!',
      parameters: {
        type: 'object',
        properties: {
          title: {
            type: 'string',
            description: 'כותרת הדוח'
          },
          content: {
            type: 'string',
            description: 'תוכן הדוח כטקסט או JSON'
          }
        },
        required: ['title', 'content']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'ask_user',
      description: 'שאלת שאלה מנחה למשתמש כדי להבין טוב יותר את הבקשה',
      parameters: {
        type: 'object',
        properties: {
          question: {
            type: 'string',
            description: 'השאלה לשאול את המשתמש'
          }
        },
        required: ['question']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'analyze_form_fields',
      description: 'ניתוח שדות הטופס בדף הנוכחי - מזהה את כל שדות הקלט, תיבות בחירה, וכפתורים. שימושי להבנת מה צריך למלא לפני חיפוש',
      parameters: {
        type: 'object',
        properties: {}
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'scrape_paginated_results',
      description: 'איסוף תוצאות מכל עמודי הדפדוף אוטומטית. עובר על כל העמודים ואוסף את הנתונים מהטבלאות. חשוב: השתמש ב-auto_collect_details=true כדי לאסוף אוטומטית פרטים מכל הקישורים!',
      parameters: {
        type: 'object',
        properties: {
          max_pages: {
            type: 'number',
            description: 'מספר עמודים מקסימלי לסרוק (ברירת מחדל: 10)'
          },
          next_button_selector: {
            type: 'string',
            description: 'סלקטור CSS של כפתור "הבא" (אופציונלי - ינסה לזהות אוטומטית)'
          },
          auto_collect_details: {
            type: 'boolean',
            description: 'איסוף אוטומטי של פרטים מכל הקישורים שנמצאו - מומלץ מאוד כשצריך מידע מפורט!'
          },
          detail_extract_instruction: {
            type: 'string',
            description: 'הוראה מה לחלץ מכל דף פרטים (ברירת מחדל: כל המידע)'
          }
        }
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'get_detail_from_link',
      description: 'כניסה לקישור ספציפי וחילוץ מידע מפורט מהדף',
      parameters: {
        type: 'object',
        properties: {
          url: {
            type: 'string',
            description: 'כתובת URL של דף הפרטים'
          },
          extract_instruction: {
            type: 'string',
            description: 'הוראה מה לחלץ מהדף (ברירת מחדל: כל המידע)'
          }
        },
        required: ['url']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'collect_details_from_links',
      description: 'כניסה למספר קישורים וחילוץ מידע מכל אחד מהם',
      parameters: {
        type: 'object',
        properties: {
          links: {
            type: 'array',
            items: { type: 'string' },
            description: 'רשימת כתובות URL לסריקה'
          },
          extract_instruction: {
            type: 'string',
            description: 'הוראה מה לחלץ מכל דף'
          },
          max_links: {
            type: 'number',
            description: 'מספר קישורים מקסימלי לעבד (ברירת מחדל: 20)'
          }
        },
        required: ['links']
      }
    }
  },
  // === Google Drive Tools ===
  {
    type: 'function',
    function: {
      name: 'gdrive_search_files',
      description: 'חיפוש קבצים ב-Google Drive לפי שם. מחזיר רשימת קבצים עם פרטים.',
      parameters: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'מילות חיפוש לשם הקובץ'
          },
          file_type: {
            type: 'string',
            enum: ['document', 'spreadsheet', 'presentation', 'pdf', 'image', 'any'],
            description: 'סוג הקובץ לחיפוש (ברירת מחדל: any)'
          },
          max_results: {
            type: 'number',
            description: 'מספר תוצאות מקסימלי (ברירת מחדל: 20)'
          }
        },
        required: ['query']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'gdrive_search_content',
      description: 'חיפוש בתוכן הקבצים ב-Google Drive (full-text search). מוצא קבצים שמכילים טקסט מסוים.',
      parameters: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'הטקסט לחפש בתוך הקבצים'
          },
          max_results: {
            type: 'number',
            description: 'מספר תוצאות מקסימלי (ברירת מחדל: 20)'
          }
        },
        required: ['query']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'gdrive_read_file',
      description: 'קריאת תוכן קובץ מ-Google Drive. תומך ב-Google Docs, Sheets, מסמכי טקסט ו-PDF.',
      parameters: {
        type: 'object',
        properties: {
          file_id: {
            type: 'string',
            description: 'מזהה הקובץ ב-Google Drive'
          }
        },
        required: ['file_id']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'gdrive_read_multiple_files',
      description: 'קריאת תוכן מספר קבצים מ-Google Drive בבת אחת.',
      parameters: {
        type: 'object',
        properties: {
          file_ids: {
            type: 'array',
            items: { type: 'string' },
            description: 'רשימת מזהי קבצים לקריאה'
          }
        },
        required: ['file_ids']
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'gdrive_list_folder',
      description: 'הצגת רשימת קבצים בתיקייה ב-Google Drive.',
      parameters: {
        type: 'object',
        properties: {
          folder_id: {
            type: 'string',
            description: 'מזהה התיקייה (השאר ריק לתיקייה הראשית)'
          },
          max_results: {
            type: 'number',
            description: 'מספר תוצאות מקסימלי (ברירת מחדל: 50)'
          }
        }
      }
    }
  },
  {
    type: 'function',
    function: {
      name: 'gdrive_recent_files',
      description: 'הצגת הקבצים האחרונים שנערכו ב-Google Drive.',
      parameters: {
        type: 'object',
        properties: {
          max_results: {
            type: 'number',
            description: 'מספר קבצים להציג (ברירת מחדל: 20)'
          }
        }
      }
    }
  },
  // === Excel Export Tool ===
  {
    type: 'function',
    function: {
      name: 'save_excel_report',
      description: 'שמירת דוח כקובץ Excel מעוצב. מתאים לנתונים טבלאיים עם עיצוב מקצועי.',
      parameters: {
        type: 'object',
        properties: {
          title: {
            type: 'string',
            description: 'כותרת הדוח ושם הקובץ'
          },
          data: {
            type: 'string',
            description: 'הנתונים בפורמט JSON (מערך אובייקטים) או "_USE_COLLECTED_DATA_" לשימוש בנתונים שנאספו'
          }
        },
        required: ['title', 'data']
      }
    }
  }
];

/**
 * Execute a tool call
 */
async function executeTool(name, args) {
  const input = typeof args === 'string' ? JSON.parse(args) : args;
  const startTime = Date.now();

  logger.info('TOOL', `Executing: ${name}`, { input });

  try {
    let result;

    switch (name) {
      case 'navigate_to_url':
        result = await navigateToUrl(input.url);
        logger.info('TOOL', `Navigation complete`, { url: input.url, result });
        return JSON.stringify(result);

      case 'extract_content':
        result = await extractContent(input.query, input.format || 'text');
        logger.info('TOOL', `Content extracted`, { query: input.query, resultLength: result.length });
        return result;

      case 'click_element':
        result = await clickElement(input.description);
        logger.info('TOOL', `Clicked element`, { description: input.description });
        return JSON.stringify(result);

      case 'fill_form':
        result = await fillForm(input.field, input.value);
        logger.info('TOOL', `Form filled`, { field: input.field, value: input.value });
        return JSON.stringify(result);

      case 'scroll_page':
        result = await scrollPage(input.direction);
        logger.info('TOOL', `Scrolled page`, { direction: input.direction });
        return JSON.stringify(result);

      case 'take_screenshot':
        result = await takeScreenshot(input.filename);
        logger.info('TOOL', `Screenshot taken`, { filename: result.filename });
        return JSON.stringify(result);

      case 'get_page_text':
        result = await getPageText();
        logger.info('TOOL', `Page text retrieved`, { length: result.length });
        return result;

      case 'get_page_links':
        result = await getPageLinks();
        logger.info('TOOL', `Links retrieved`, { count: result.length });
        return JSON.stringify(result, null, 2);

      case 'observe_page':
        result = await observePage();
        logger.info('TOOL', `Page observed`, { url: result.url, title: result.title });
        return JSON.stringify(result, null, 2);

      case 'analyze_form_fields':
        result = await analyzeFormFields();
        logger.info('TOOL', `Form fields analyzed`, {
          formCount: result.forms?.length || 0,
          standaloneCount: result.standaloneInputs?.length || 0
        });
        return JSON.stringify(result, null, 2);

      case 'scrape_paginated_results':
        result = await scrapePaginatedResults({
          maxPages: input.max_pages || 10,
          nextButtonSelector: input.next_button_selector,
          autoCollectDetails: input.auto_collect_details || false,
          detailExtractInstruction: input.detail_extract_instruction
        });
        logger.info('TOOL', `Pagination scrape complete`, {
          totalPages: result.totalPages,
          totalResults: result.totalResults,
          detailsCollected: result.detailsCollected || 0
        });
        // טיפול בתוצאות גדולות - שמירה בזיכרון והחזרת סיכום
        return await handleLargeResult(result, 'scrape_paginated_results');

      case 'get_detail_from_link':
        result = await getDetailFromLink(input.url, input.extract_instruction);
        logger.info('TOOL', `Detail extracted`, { url: input.url, success: result.success });
        return JSON.stringify(result, null, 2);

      case 'collect_details_from_links':
        result = await collectDetailsFromLinks(
          input.links,
          input.extract_instruction,
          input.max_links || 20
        );
        logger.info('TOOL', `Details collected`, {
          total: result.total,
          successful: result.successful
        });
        return JSON.stringify(result, null, 2);

      case 'save_report': {
        logger.info('TOOL', `Saving report`, { title: input.title });
        await fs.mkdir(OUTPUT_DIR, { recursive: true });
        const sanitizedTitle = input.title.replace(/[^a-zA-Z0-9\u0590-\u05FF\s-]/g, '_').slice(0, 50);
        const filename = `${sanitizedTitle}_${Date.now()}.docx`;
        const filePath = path.join(OUTPUT_DIR, filename);

        // בדוק אם צריך להשתמש בנתונים שנשמרו
        let reportContent = input.content;
        let directData = null; // נתונים ישירים ללא צורך בפרסור

        if (input.content === '_USE_COLLECTED_DATA_' && collectedLargeData) {
          logger.info('TOOL', `Using collected large data with ${collectedLargeData.results?.length || 0} records`);
          // שמור את הנתונים ישירות ללא המרה למחרוזת
          directData = collectedLargeData.results || collectedLargeData;
          reportContent = JSON.stringify(directData, null, 2);
        }

        // פונקציה לניקוי HTML entities
        const decodeHtmlEntities = (text) => {
          if (!text || typeof text !== 'string') return text;
          return text
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&#39;/g, "'")
            .replace(/&nbsp;/g, ' ');
        };

        // צבעים מקצועיים
        const colors = {
          primary: '1e3a5f',      // כחול כהה מקצועי
          secondary: '2563eb',    // כחול בהיר
          accent: '0891b2',       // טורקיז
          text: '1f2937',         // אפור כהה
          textLight: '6b7280',    // אפור בינוני
          background: 'f8fafc',   // רקע בהיר
          white: 'ffffff',
          border: 'e2e8f0',
          success: '059669',
          tableHeader: '1e40af',  // כחול כהה לכותרות
          tableAlt: 'f1f5f9'      // אפור בהיר לשורות
        };

        const docContent = [];
        const currentDate = new Date();
        const formattedDate = currentDate.toLocaleDateString('he-IL', {
          year: 'numeric',
          month: 'long',
          day: 'numeric'
        });
        const formattedTime = currentDate.toLocaleTimeString('he-IL', {
          hour: '2-digit',
          minute: '2-digit'
        });

        // === כותרת ראשית עם עיצוב מקצועי ===
        docContent.push(
          new Paragraph({
            children: [
              new TextRun({
                text: decodeHtmlEntities(input.title),
                bold: true,
                size: 56,
                font: 'Arial',
                color: colors.primary
              })
            ],
            alignment: AlignmentType.RIGHT,
            spacing: { after: 200 }
          })
        );

        // קו תחתון דקורטיבי
        docContent.push(
          new Paragraph({
            children: [],
            border: {
              bottom: { style: BorderStyle.SINGLE, size: 24, color: colors.secondary }
            },
            spacing: { after: 400 }
          })
        );

        // === תיבת מידע מנהלים ===
        const infoTable = new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
            bottom: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
            left: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
            right: { style: BorderStyle.SINGLE, size: 1, color: colors.border }
          },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({ text: '📅  ', size: 22 }),
                        new TextRun({ text: 'תאריך הפקה: ', bold: true, size: 22, font: 'Arial', color: colors.textLight }),
                        new TextRun({ text: formattedDate, size: 22, font: 'Arial', color: colors.text })
                      ],
                      alignment: AlignmentType.RIGHT
                    })
                  ],
                  shading: { fill: colors.background },
                  margins: { top: 150, bottom: 150, left: 200, right: 200 },
                  borders: {
                    top: { style: BorderStyle.NONE },
                    bottom: { style: BorderStyle.NONE },
                    left: { style: BorderStyle.NONE },
                    right: { style: BorderStyle.SINGLE, size: 1, color: colors.border }
                  }
                }),
                new TableCell({
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({ text: '🕐  ', size: 22 }),
                        new TextRun({ text: 'שעה: ', bold: true, size: 22, font: 'Arial', color: colors.textLight }),
                        new TextRun({ text: formattedTime, size: 22, font: 'Arial', color: colors.text })
                      ],
                      alignment: AlignmentType.RIGHT
                    })
                  ],
                  shading: { fill: colors.background },
                  margins: { top: 150, bottom: 150, left: 200, right: 200 },
                  borders: {
                    top: { style: BorderStyle.NONE },
                    bottom: { style: BorderStyle.NONE },
                    left: { style: BorderStyle.NONE },
                    right: { style: BorderStyle.NONE }
                  }
                })
              ]
            })
          ]
        });
        docContent.push(infoTable);
        docContent.push(new Paragraph({ spacing: { after: 400 } }));

        // ניסיון לפרסר JSON ולהציג כטבלה - עם ניקוי מתקדם
        let contentParsed = null;

        // פונקציה לחילוץ JSON עם איזון סוגריים
        const extractBalancedJson = (str, startChar) => {
          const endChar = startChar === '[' ? ']' : '}';
          const startIdx = str.indexOf(startChar);
          if (startIdx === -1) return null;

          let depth = 0;
          let inString = false;
          let escape = false;

          for (let i = startIdx; i < str.length; i++) {
            const char = str[i];

            if (escape) {
              escape = false;
              continue;
            }

            if (char === '\\') {
              escape = true;
              continue;
            }

            if (char === '"' && !escape) {
              inString = !inString;
              continue;
            }

            if (inString) continue;

            if (char === startChar) depth++;
            if (char === endChar) depth--;

            if (depth === 0) {
              return str.substring(startIdx, i + 1);
            }
          }
          return null;
        };

        // פונקציה לניקוי מתקדם של מחרוזת JSON
        const cleanJsonString = (str) => {
          if (!str || typeof str !== 'string') return str;
          return str
            // ניקוי HTML entities (גם בצורה מקודדת כפולה)
            .replace(/&amp;quot;/g, '"')
            .replace(/&amp;apos;/g, "'")
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&#39;/g, "'")
            .replace(/&nbsp;/g, ' ')
            // ניקוי תווי בקרה בעייתיים (RTL/LTR markers) - גם בתוך מחרוזות
            .replace(/[\u200F\u200E\u202A\u202B\u202C\u202D\u202E\u2066\u2067\u2068\u2069\u00A0]/g, '')
            // המר גרשיים חכמים לרגילים
            .replace(/[""]/g, '"')
            .replace(/['']/g, "'")
            // ניקוי רווחים מיותרים בתחילת ובסוף
            .trim();
        };

        // פונקציה לתיקון JSON שבור
        const fixBrokenJson = (str) => {
          if (!str || typeof str !== 'string') return str;
          // תקן newlines בתוך מחרוזות
          let result = '';
          let inString = false;
          let escape = false;
          for (let i = 0; i < str.length; i++) {
            const char = str[i];
            if (escape) {
              result += char;
              escape = false;
              continue;
            }
            if (char === '\\') {
              result += char;
              escape = true;
              continue;
            }
            if (char === '"') {
              inString = !inString;
              result += char;
              continue;
            }
            if (inString && (char === '\n' || char === '\r')) {
              result += '\\n'; // המר newline לא-escaped ל-escaped
              continue;
            }
            result += char;
          }
          return result;
        };

        // אם יש נתונים ישירים, השתמש בהם ללא פרסור
        if (directData) {
          logger.info('TOOL', `Using direct data, skipping JSON parse`);
          contentParsed = Array.isArray(directData) ? directData : [directData];
        } else {
          // ניסיונות פירסור שונים
          const contentToTry = reportContent || '';
          const cleanedContent = cleanJsonString(contentToTry);
          const fixedContent = fixBrokenJson(cleanedContent);

          logger.info('TOOL', `Attempting JSON parse`, { contentLength: fixedContent.length });

          // ניסיון 1: פרסור ישיר
          try {
            contentParsed = JSON.parse(fixedContent);
            logger.info('TOOL', `Direct JSON parse succeeded`);
          } catch (e1) {
            logger.info('TOOL', `Direct parse failed: ${e1.message}`);
            // ניסיון 2: חילוץ מערך JSON עם איזון סוגריים
            try {
              const arrayJson = extractBalancedJson(fixedContent, '[');
              if (arrayJson) {
                contentParsed = JSON.parse(arrayJson);
                logger.info('TOOL', `Array extraction succeeded`);
              }
            } catch (e2) {
              logger.info('TOOL', `Array extraction failed: ${e2.message}`);
              // ניסיון 3: חילוץ אובייקט JSON
              try {
                const objectJson = extractBalancedJson(fixedContent, '{');
                if (objectJson) {
                  contentParsed = JSON.parse(objectJson);
                  logger.info('TOOL', `Object extraction succeeded`);
                }
              } catch (e3) {
                logger.info('TOOL', `Object extraction failed: ${e3.message}`);
                // ניסיון 4: נסה לפרסר עם regex גנרי
                try {
                  const jsonMatch = fixedContent.match(/\[[\s\S]*\]/);
                  if (jsonMatch) {
                    contentParsed = JSON.parse(jsonMatch[0]);
                    logger.info('TOOL', `Regex array extraction succeeded`);
                  }
                } catch (e4) {
                  logger.info('TOOL', `All parsing attempts failed`);
                  contentParsed = null;
                }
              }
            }
          }
        }

        // בדיקה אם יש מפתח שמכיל מערך
        if (contentParsed && !Array.isArray(contentParsed) && typeof contentParsed === 'object') {
          for (const key of Object.keys(contentParsed)) {
            if (Array.isArray(contentParsed[key])) {
              contentParsed = contentParsed[key];
              break;
            }
          }
        }

        // וידוא שיש לנו מערך תקין עם לפחות אלמנט אחד שהוא אובייקט
        if (contentParsed && !Array.isArray(contentParsed)) {
          // אם קיבלנו אובייקט בודד, נהפוך למערך
          contentParsed = [contentParsed];
        }

        logger.info('TOOL', `JSON parsing result`, { success: contentParsed !== null, isArray: Array.isArray(contentParsed), length: contentParsed?.length });

        if (Array.isArray(contentParsed) && contentParsed.length > 0 && typeof contentParsed[0] === 'object') {
          // סינון עמודות - הסתר עמודות פנימיות וקישורים
          const allKeys = Object.keys(contentParsed[0]);
          const hiddenPatterns = ['_link', '_detailLink', 'פרטים_', '_dataAvailable', '_instruction', '_notice'];
          const visibleKeys = allKeys.filter(key =>
            !hiddenPatterns.some(pattern => key.includes(pattern) || key.endsWith(pattern))
          );

          // הגבל ל-8 עמודות מקסימום בטבלה
          const MAX_TABLE_COLUMNS = 8;
          const useCardLayout = visibleKeys.length > MAX_TABLE_COLUMNS;
          const keys = useCardLayout ? visibleKeys : visibleKeys.slice(0, MAX_TABLE_COLUMNS);

          const recordCount = contentParsed.length;

          logger.info('TOOL', `Report layout`, {
            allKeys: allKeys.length,
            visibleKeys: visibleKeys.length,
            displayKeys: keys.length,
            useCardLayout
          });

          // === תיבת סיכום מנהלים ===
          docContent.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: '📊  תקציר מנהלים',
                  bold: true,
                  size: 28,
                  font: 'Arial',
                  color: colors.primary
                })
              ],
              alignment: AlignmentType.RIGHT,
              spacing: { before: 200, after: 200 }
            })
          );

          const summaryTable = new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: String(recordCount), bold: true, size: 48, font: 'Arial', color: colors.secondary }),
                        ],
                        alignment: AlignmentType.CENTER
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: 'רשומות', size: 22, font: 'Arial', color: colors.textLight }),
                        ],
                        alignment: AlignmentType.CENTER
                      })
                    ],
                    shading: { fill: colors.background },
                    margins: { top: 200, bottom: 200, left: 150, right: 150 },
                    borders: {
                      top: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      bottom: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      left: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      right: { style: BorderStyle.SINGLE, size: 1, color: colors.border }
                    },
                    verticalAlign: VerticalAlign.CENTER
                  }),
                  new TableCell({
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: String(keys.length), bold: true, size: 48, font: 'Arial', color: colors.accent }),
                        ],
                        alignment: AlignmentType.CENTER
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: 'שדות מידע', size: 22, font: 'Arial', color: colors.textLight }),
                        ],
                        alignment: AlignmentType.CENTER
                      })
                    ],
                    shading: { fill: colors.background },
                    margins: { top: 200, bottom: 200, left: 150, right: 150 },
                    borders: {
                      top: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      bottom: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      left: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      right: { style: BorderStyle.SINGLE, size: 1, color: colors.border }
                    },
                    verticalAlign: VerticalAlign.CENTER
                  }),
                  new TableCell({
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: '✓', bold: true, size: 48, font: 'Arial', color: colors.success }),
                        ],
                        alignment: AlignmentType.CENTER
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: 'נתונים מאומתים', size: 22, font: 'Arial', color: colors.textLight }),
                        ],
                        alignment: AlignmentType.CENTER
                      })
                    ],
                    shading: { fill: colors.background },
                    margins: { top: 200, bottom: 200, left: 150, right: 150 },
                    borders: {
                      top: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      bottom: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      left: { style: BorderStyle.SINGLE, size: 1, color: colors.border },
                      right: { style: BorderStyle.SINGLE, size: 1, color: colors.border }
                    },
                    verticalAlign: VerticalAlign.CENTER
                  })
                ]
              })
            ]
          });
          docContent.push(summaryTable);
          docContent.push(new Paragraph({ spacing: { after: 400 } }));

          // === כותרת טבלת נתונים ===
          docContent.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: '📋  פירוט הנתונים',
                  bold: true,
                  size: 28,
                  font: 'Arial',
                  color: colors.primary
                })
              ],
              alignment: AlignmentType.RIGHT,
              spacing: { before: 200, after: 300 }
            })
          );

          const borderStyle = {
            style: BorderStyle.SINGLE,
            size: 1,
            color: colors.border
          };

          if (useCardLayout) {
            // === פריסת כרטיסים - לכל רשומה טבלה משלה ===
            contentParsed.forEach((row, idx) => {
              // כותרת הרשומה
              docContent.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: `רשומה ${idx + 1}`,
                      bold: true,
                      size: 24,
                      font: 'Arial',
                      color: colors.secondary
                    })
                  ],
                  alignment: AlignmentType.RIGHT,
                  spacing: { before: 300, after: 150 },
                  border: {
                    bottom: { style: BorderStyle.SINGLE, size: 6, color: colors.secondary }
                  }
                })
              );

              // טבלת key-value לרשומה
              const cardRows = keys.map(key => {
                let val = row[key];
                if (typeof val === 'object') val = JSON.stringify(val);
                if (val === null || val === undefined || val === '') val = '—';
                val = decodeHtmlEntities(String(val));

                return new TableRow({
                  children: [
                    new TableCell({
                      children: [new Paragraph({
                        children: [new TextRun({
                          text: decodeHtmlEntities(key),
                          bold: true,
                          font: 'Arial',
                          size: 20,
                          color: colors.primary
                        })],
                        alignment: AlignmentType.RIGHT
                      })],
                      width: { size: 25, type: WidthType.PERCENTAGE },
                      shading: { fill: colors.background },
                      borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                      margins: { top: 80, bottom: 80, left: 100, right: 100 },
                      verticalAlign: VerticalAlign.CENTER
                    }),
                    new TableCell({
                      children: [new Paragraph({
                        children: [new TextRun({
                          text: val,
                          font: 'Arial',
                          size: 20,
                          color: colors.text
                        })],
                        alignment: AlignmentType.RIGHT
                      })],
                      width: { size: 75, type: WidthType.PERCENTAGE },
                      shading: { fill: colors.white },
                      borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                      margins: { top: 80, bottom: 80, left: 100, right: 100 },
                      verticalAlign: VerticalAlign.CENTER
                    })
                  ]
                });
              });

              docContent.push(new Table({
                rows: cardRows,
                width: { size: 100, type: WidthType.PERCENTAGE }
              }));

              // רווח בין רשומות
              docContent.push(new Paragraph({ spacing: { after: 200 } }));
            });
          } else {
            // === טבלה רגילה - מקסימום 8 עמודות ===
            const tableRows = [];

            // כותרות טבלה
            tableRows.push(
              new TableRow({
                tableHeader: true,
                height: { value: 600, rule: 'atLeast' },
                children: keys.map(key => new TableCell({
                  children: [new Paragraph({
                    children: [new TextRun({
                      text: decodeHtmlEntities(key),
                      bold: true,
                      font: 'Arial',
                      size: 20,
                      color: colors.white
                    })],
                    alignment: AlignmentType.CENTER
                  })],
                  width: { size: Math.floor(100 / keys.length), type: WidthType.PERCENTAGE },
                  shading: { fill: colors.tableHeader },
                  borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                  margins: { top: 100, bottom: 100, left: 60, right: 60 },
                  verticalAlign: VerticalAlign.CENTER
                }))
              })
            );

            // שורות נתונים
            contentParsed.forEach((row, idx) => {
              tableRows.push(
                new TableRow({
                  height: { value: 450, rule: 'atLeast' },
                  children: keys.map(key => {
                    let val = row[key];
                    if (typeof val === 'object') val = JSON.stringify(val);
                    if (val === null || val === undefined) val = '—';
                    val = decodeHtmlEntities(String(val));
                    // חתוך ערכים ארוכים
                    if (val.length > 50) val = val.slice(0, 47) + '...';
                    return new TableCell({
                      children: [new Paragraph({
                        children: [new TextRun({
                          text: val,
                          font: 'Arial',
                          size: 18,
                          color: colors.text
                        })],
                        alignment: AlignmentType.RIGHT
                      })],
                      width: { size: Math.floor(100 / keys.length), type: WidthType.PERCENTAGE },
                      shading: { fill: idx % 2 === 0 ? colors.white : colors.tableAlt },
                      borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                      margins: { top: 80, bottom: 80, left: 60, right: 60 },
                      verticalAlign: VerticalAlign.CENTER
                    });
                  })
                })
              );
            });

            docContent.push(new Table({
              rows: tableRows,
              width: { size: 100, type: WidthType.PERCENTAGE }
            }));
          }

          // הערת שוליים
          docContent.push(new Paragraph({ spacing: { after: 300 } }));
          docContent.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: `נתונים אלו נאספו באופן אוטומטי. סה"כ ${recordCount} רשומות.`,
                  size: 18,
                  font: 'Arial',
                  color: colors.textLight,
                  italics: true
                })
              ],
              alignment: AlignmentType.RIGHT,
              spacing: { before: 200 }
            })
          );
        } else {
          // טקסט רגיל
          const text = decodeHtmlEntities(reportContent || '');
          const lines = text.split(/\n+/).filter(l => l.trim());

          lines.forEach(line => {
            const isSubheading = line.length < 60 && (line.endsWith(':') || line.startsWith('•'));

            docContent.push(
              new Paragraph({
                children: [new TextRun({
                  text: line.trim(),
                  font: 'Arial',
                  size: isSubheading ? 26 : 24,
                  bold: isSubheading,
                  color: isSubheading ? colors.primary : colors.text
                })],
                alignment: AlignmentType.RIGHT,
                spacing: { after: isSubheading ? 200 : 150 }
              })
            );
          });
        }

        // === יצירת המסמך עם Header ו-Footer ===
        const doc = new Document({
          sections: [{
            properties: {
              page: {
                margin: {
                  top: 1200,
                  right: 1000,
                  bottom: 1200,
                  left: 1000
                }
              }
            },
            headers: {
              default: new Header({
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: 'דוח אוטומטי',
                        size: 18,
                        font: 'Arial',
                        color: colors.textLight
                      }),
                      new TextRun({
                        text: '  |  ',
                        size: 18,
                        color: colors.border
                      }),
                      new TextRun({
                        text: decodeHtmlEntities(input.title),
                        size: 18,
                        font: 'Arial',
                        color: colors.textLight,
                        bold: true
                      })
                    ],
                    alignment: AlignmentType.RIGHT,
                    border: {
                      bottom: { style: BorderStyle.SINGLE, size: 6, color: colors.border }
                    }
                  })
                ]
              })
            },
            footers: {
              default: new Footer({
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: `הופק ב-${formattedDate}`,
                        size: 18,
                        font: 'Arial',
                        color: colors.textLight
                      }),
                      new TextRun({
                        text: '  |  עמוד ',
                        size: 18,
                        color: colors.textLight
                      }),
                      new TextRun({
                        children: [PageNumber.CURRENT],
                        size: 18,
                        color: colors.textLight
                      }),
                      new TextRun({
                        text: ' מתוך ',
                        size: 18,
                        color: colors.textLight
                      }),
                      new TextRun({
                        children: [PageNumber.TOTAL_PAGES],
                        size: 18,
                        color: colors.textLight
                      })
                    ],
                    alignment: AlignmentType.CENTER,
                    border: {
                      top: { style: BorderStyle.SINGLE, size: 6, color: colors.border }
                    }
                  })
                ]
              })
            },
            children: docContent
          }]
        });

        const buffer = await Packer.toBuffer(doc);
        await fs.writeFile(filePath, buffer);

        const reportResult = { success: true, message: `הדוח נשמר: ${filename}`, filename };
        logger.info('TOOL', `Report saved`, { filename });
        return JSON.stringify(reportResult);
      }

      case 'ask_user':
        logger.info('TOOL', `Asking user`, { question: input.question });
        return JSON.stringify({ type: 'question', question: input.question });

      // === Google Drive Tools ===
      case 'gdrive_search_files': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        const mimeTypeMap = {
          'document': 'application/vnd.google-apps.document',
          'spreadsheet': 'application/vnd.google-apps.spreadsheet',
          'presentation': 'application/vnd.google-apps.presentation',
          'pdf': 'application/pdf',
          'image': 'image/'
        };
        const mimeType = input.file_type && input.file_type !== 'any' ? mimeTypeMap[input.file_type] : null;
        result = await gdriveSearchFiles(input.query, mimeType, input.max_results || 20);
        logger.info('TOOL', `Google Drive search complete`, { query: input.query, resultsCount: result.length });
        return JSON.stringify({ success: true, files: result, count: result.length }, null, 2);
      }

      case 'gdrive_search_content': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        result = await gdriveSearchContent(input.query, input.max_results || 20);
        logger.info('TOOL', `Google Drive content search complete`, { query: input.query, resultsCount: result.length });
        return JSON.stringify({ success: true, files: result, count: result.length }, null, 2);
      }

      case 'gdrive_read_file': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        result = await gdriveReadFile(input.file_id);
        logger.info('TOOL', `Google Drive file read`, { fileId: input.file_id, contentLength: result.content?.length || 0 });
        return JSON.stringify(result, null, 2);
      }

      case 'gdrive_read_multiple_files': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        result = await gdriveReadMultiple(input.file_ids);
        logger.info('TOOL', `Google Drive multiple files read`, { filesCount: input.file_ids.length, successCount: result.filter(r => r.success).length });
        return JSON.stringify({ success: true, files: result }, null, 2);
      }

      case 'gdrive_list_folder': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        result = await gdriveListFolder(input.folder_id || 'root', input.max_results || 50);
        logger.info('TOOL', `Google Drive folder listed`, { folderId: input.folder_id || 'root', filesCount: result.length });
        return JSON.stringify({ success: true, files: result, count: result.length }, null, 2);
      }

      case 'gdrive_recent_files': {
        if (!await gdriveIsAuthenticated()) {
          return JSON.stringify({ error: 'לא מחובר ל-Google Drive. יש להתחבר דרך הממשק.' });
        }
        result = await gdriveGetRecent(input.max_results || 20);
        logger.info('TOOL', `Google Drive recent files`, { count: result.length });
        return JSON.stringify({ success: true, files: result, count: result.length }, null, 2);
      }

      // === Excel Export Tool ===
      case 'save_excel_report': {
        logger.info('TOOL', `Saving Excel report`, { title: input.title });

        let reportData;
        if (input.data === '_USE_COLLECTED_DATA_' && collectedLargeData) {
          logger.info('TOOL', `Using collected large data for Excel`);
          reportData = collectedLargeData.results || collectedLargeData;
        } else {
          try {
            reportData = JSON.parse(input.data);
          } catch {
            return JSON.stringify({ error: 'הנתונים חייבים להיות בפורמט JSON תקין (מערך אובייקטים)' });
          }
        }

        if (!Array.isArray(reportData)) {
          reportData = [reportData];
        }

        result = await createExcelReport(input.title, reportData);
        logger.info('TOOL', `Excel report saved`, { filename: result.filename, records: result.records });
        return JSON.stringify(result, null, 2);
      }

      default:
        logger.warn('TOOL', `Unknown tool: ${name}`);
        throw new Error(`כלי לא מוכר: ${name}`);
    }
  } catch (err) {
    const duration = Date.now() - startTime;
    logger.error('TOOL', `Tool ${name} failed after ${duration}ms`, { error: err.message });
    throw err;
  }
}

/**
 * Run the agent with the given query
 */
export async function runAgent(query, conversationHistory = []) {
  const client = new OpenAI();

  const systemPrompt = `אתה סוכן AI לאיסוף מידע מאתרים בעברית.

התפקיד שלך:
1. לעזור למשתמשים לאסוף מידע מאתרים
2. לגלוש באתרים כמו משתמש אנושי
3. לחלץ מידע רלוונטי ולהציג אותו למשתמש בצורה מסודרת
4. לשאול שאלות מנחות כשהבקשה לא ברורה

יכולות בסיסיות:
- ניווט לאתרים
- חילוץ מידע ספציפי
- לחיצה על אלמנטים וניווט בין דפים
- גלילה לראות יותר תוכן
- צילום מסך

יכולות מתקדמות:
- analyze_form_fields: ניתוח שדות טופס בדף
- scrape_paginated_results: איסוף נתונים מכל עמודי הדפדוף אוטומטית. חשוב מאוד: השתמש ב-auto_collect_details=true כדי לאסוף אוטומטית פרטים מכל הקישורים!

זרימת עבודה מומלצת לאיסוף מידע מאתר עם תוצאות מרובות:
1. navigate_to_url - נווט לאתר
2. observe_page - התבונן בדף
3. analyze_form_fields - הבן אילו שדות יש למלא (אם יש טופס חיפוש)
4. fill_form + click_element - מלא את הטופס ושלח
5. scrape_paginated_results עם auto_collect_details=true - אסוף תוצאות מכל העמודים + פרטים מכל הקישורים!

חשוב מאוד - כשמבקשים מידע מפורט מכמה עמודים:
- תמיד השתמש ב-scrape_paginated_results עם auto_collect_details=true
- זה יאסוף אוטומטית את כל הנתונים מכל העמודים ויכנס לכל קישור לפרטים נוספים
- אל תאסוף רק חלק מהנתונים - אסוף את הכל!

כללים חשובים:
1. תמיד התחל בהתבוננות בדף (observe_page) כדי להבין מה יש בו
2. אם הבקשה לא ברורה - שאל שאלות מנחות (ask_user)
3. הצג את המידע שאספת בתשובה שלך בצורה ברורה ומסודרת
4. אל תשמור קבצים אלא אם המשתמש מבקש זאת במפורש!
5. כתוב את כל ההודעות בעברית
6. היה יעיל - השתמש בכלים המתקדמים כשיש הרבה תוצאות
7. אם אלמנט לא קיים בדף - אל תנסה לפעול עליו! עבוד עם מה שיש
8. כשיש הרבה עמודי תוצאות - השתמש ב-scrape_paginated_results במקום לעבור ידנית

כשהמשתמש שואל על מחקר או נושא כללי (לא URL ספציפי), שאל אותו:
- מה בדיוק מעניין אותו?
- באילו אתרים לחפש?

כשאתה שומר דוח (save_report):
- אם קיבלת הודעה עם "_dataAvailable: true" או הוראה להשתמש ב-"_USE_COLLECTED_DATA_", שלח content="_USE_COLLECTED_DATA_" בדיוק ככה
- אחרת, הכן את התוכן בפורמט JSON מובנה עם מערך של אובייקטים
- חשוב מאוד! כשיש נתונים שנאספו, תמיד השתמש ב-"_USE_COLLECTED_DATA_" כדי לקבל דוח מעוצב עם טבלה יפה
לדוגמה:
[
  {"מספר_בקשה": "123", "כתובת": "רחוב הפרחים", "סטטוס": "מאושר", "תאריך": "01/01/2025"},
  {"מספר_בקשה": "456", "כתובת": "רחוב הדקלים", "סטטוס": "בטיפול", "תאריך": "15/01/2025"}
]
זה יאפשר יצירת טבלה מסודרת במסמך Word.`;

  const messages = [
    { role: 'system', content: systemPrompt },
    ...conversationHistory,
    { role: 'user', content: query }
  ];

  const toolCallsLog = [];
  let finalResponse = '';
  let questionToAsk = null;

  logger.info('AGENT', `Starting agent run`, { query, historyLength: conversationHistory.length });

  try {
    // Initialize browser
    await initBrowser();
    logger.info('AGENT', 'Browser initialized');

    // Agentic loop
    let iterations = 0;
    const maxIterations = 30; // Increased for pagination tasks

    while (iterations < maxIterations) {
      iterations++;
      logger.info('AGENT', `Iteration ${iterations}/${maxIterations}`);

      const response = await client.chat.completions.create({
        model: 'gpt-4o',
        max_completion_tokens: 4096,
        tools,
        messages
      });

      const message = response.choices[0].message;
      const finishReason = response.choices[0].finish_reason;

      logger.debug('AGENT', `LLM response`, {
        finishReason,
        hasToolCalls: !!message.tool_calls,
        toolCount: message.tool_calls?.length || 0
      });

      messages.push(message);

      // Check if we're done
      if (finishReason === 'stop') {
        finalResponse = message.content || '';
        logger.info('AGENT', `Agent completed`, {
          iterations,
          responseLength: finalResponse.length
        });
        break;
      }

      // Handle tool calls
      if (finishReason === 'tool_calls' && message.tool_calls) {
        for (const toolCall of message.tool_calls) {
          const name = toolCall.function.name;
          const args = toolCall.function.arguments;

          toolCallsLog.push({
            tool: name,
            input: args,
            iteration: iterations,
            timestamp: new Date().toISOString()
          });

          let result;
          try {
            result = await executeTool(name, args);

            // Check if this is a question for the user
            try {
              const parsed = JSON.parse(result);
              if (parsed.type === 'question') {
                questionToAsk = parsed.question;
                logger.info('AGENT', `Agent asking user question`, { question: parsed.question });
              }
            } catch {
              // Not JSON or no question, continue normally
            }
          } catch (error) {
            logger.error('AGENT', `Tool execution failed`, { tool: name, error: error.message });
            result = JSON.stringify({ error: error.message });
          }

          messages.push({
            role: 'tool',
            tool_call_id: toolCall.id,
            content: result
          });
        }
      }

      // If we asked a question, break to get user response
      if (questionToAsk) {
        break;
      }
    }

    if (iterations >= maxIterations) {
      logger.warn('AGENT', `Reached max iterations`, { maxIterations, toolCalls: toolCallsLog.length });
      finalResponse = 'הגעתי למגבלת הפעולות. הנה מה שהצלחתי לאסוף עד כה.';
    }

  } catch (error) {
    logger.error('AGENT', `Agent error`, { error: error.message, stack: error.stack });
    finalResponse = `שגיאה: ${error.message}`;
  }

  logger.info('AGENT', `Agent run complete`, {
    totalToolCalls: toolCallsLog.length,
    hasQuestion: !!questionToAsk,
    responseLength: finalResponse.length
  });

  return {
    response: finalResponse,
    toolCalls: toolCallsLog,
    question: questionToAsk,
    conversationHistory: messages,
    logs: logger.getRecentLogs(100)
  };
}

/**
 * Get list of saved files (sorted by newest first)
 */
export async function getOutputFiles() {
  try {
    await fs.mkdir(OUTPUT_DIR, { recursive: true });
    const files = await fs.readdir(OUTPUT_DIR, { withFileTypes: true });

    const result = [];
    for (const file of files) {
      if (file.isFile() && !file.name.startsWith('.')) {
        const filePath = path.join(OUTPUT_DIR, file.name);
        const stats = await fs.stat(filePath);
        result.push({ name: file.name, mtime: stats.mtime.getTime() });
      } else if (file.isDirectory() && file.name === 'screenshots') {
        const screenshots = await fs.readdir(path.join(OUTPUT_DIR, 'screenshots'));
        for (const ss of screenshots) {
          if (!ss.startsWith('.')) {
            const ssPath = path.join(OUTPUT_DIR, 'screenshots', ss);
            const stats = await fs.stat(ssPath);
            result.push({ name: `screenshots/${ss}`, mtime: stats.mtime.getTime() });
          }
        }
      }
    }

    // Sort by modification time (newest first)
    result.sort((a, b) => b.mtime - a.mtime);

    // Return only file names
    return result.map(f => f.name);
  } catch {
    return [];
  }
}

/**
 * Get output directory path
 */
export function getOutputDir() {
  return OUTPUT_DIR;
}

export { closeBrowser };
