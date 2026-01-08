import { Stagehand } from '@browserbasehq/stagehand';
import fs from 'fs/promises';
import path from 'path';
import { fileURLToPath } from 'url';
import { withRetry, withTimeout, createCircuitBreaker, gracefulDegradation } from './utils/retry.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_DIR = path.join(__dirname, '..', 'output');
const SCREENSHOTS_DIR = path.join(OUTPUT_DIR, 'screenshots');

// Configuration constants
const EXTRACTION_TIMEOUT_MS = 60000; // 60 seconds per extraction
const PAGE_TIMEOUT_MS = 30000; // 30 seconds for navigation

let stagehand = null;
let page = null;

// Circuit breaker for Stagehand extraction (initialized lazily)
let extractionCircuitBreaker = null;

/**
 * Initialize Stagehand browser
 */
export async function initBrowser() {
  if (stagehand) {
    return { stagehand, page };
  }

  await fs.mkdir(OUTPUT_DIR, { recursive: true });
  await fs.mkdir(SCREENSHOTS_DIR, { recursive: true });

  stagehand = new Stagehand({
    env: 'LOCAL',
    modelName: 'gpt-4o',
    modelClientOptions: {
      apiKey: process.env.OPENAI_API_KEY
    },
    enableCaching: true,
    headless: true,
    verbose: 1
  });

  await stagehand.init();
  page = stagehand.page;

  // Set Hebrew locale
  await page.context().setExtraHTTPHeaders({
    'Accept-Language': 'he-IL,he;q=0.9,en;q=0.8'
  });

  console.log('Browser initialized with Hebrew locale');
  return { stagehand, page };
}

/**
 * Close the browser
 */
export async function closeBrowser() {
  if (stagehand) {
    await stagehand.close();
    stagehand = null;
    page = null;
    console.log('Browser closed');
  }
}

/**
 * Navigate to a URL with retry logic
 */
export async function navigateToUrl(url) {
  const { page } = await initBrowser();

  // Add protocol if missing
  if (!url.startsWith('http://') && !url.startsWith('https://')) {
    url = 'https://' + url;
  }

  const MAX_RETRIES = 2;
  let lastError = null;

  for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
    try {
      console.log(`[Navigation] Attempt ${attempt}/${MAX_RETRIES} to navigate to: ${url}`);

      await page.goto(url, {
        waitUntil: 'domcontentloaded',
        timeout: PAGE_TIMEOUT_MS
      });
      await page.waitForTimeout(1000); // Wait for dynamic content

      const title = await page.title();
      return {
        success: true,
        url: page.url(),
        title
      };
    } catch (error) {
      lastError = error;
      console.log(`[Navigation] Attempt ${attempt} failed: ${error.message}`);

      // If it's a timeout or network error, retry
      if (attempt < MAX_RETRIES && (
        error.message.includes('timeout') ||
        error.message.includes('net::') ||
        error.message.includes('ERR_')
      )) {
        await page.waitForTimeout(1000); // Wait before retry
        continue;
      }
    }
  }

  // All retries failed - return graceful error
  console.log(`[Navigation] All ${MAX_RETRIES} attempts failed for: ${url}`);
  return {
    success: false,
    url: url,
    title: null,
    error: `לא הצלחתי להגיע לאתר: ${lastError?.message || 'שגיאת חיבור'}. האתר עשוי להיות לא זמין או חסום.`
  };
}

/**
 * Extract content from the current page using AI
 * Uses circuit breaker pattern and fallback extraction for reliability
 */
import { z } from 'zod';

/**
 * Initialize the circuit breaker for extraction (lazy initialization)
 */
function getExtractionCircuitBreaker(stagehand) {
  if (!extractionCircuitBreaker) {
    const extractFn = async (query) => {
      return stagehand.extract({
        instruction: query,
        schema: z.any(),
        modelName: 'gpt-4o'
      });
    };

    extractionCircuitBreaker = createCircuitBreaker(extractFn, {
      timeout: EXTRACTION_TIMEOUT_MS,
      errorThresholdPercentage: 60,
      resetTimeout: 30000,
      volumeThreshold: 2
    });

    // Add fallback when circuit opens
    extractionCircuitBreaker.fallback((query) => {
      console.log('[CircuitBreaker] Using fallback extraction for:', query);
      return { _fallback: true, _query: query };
    });
  }
  return extractionCircuitBreaker;
}

/**
 * Fallback extraction using native Playwright (no AI dependency)
 */
async function fallbackTableExtraction(page) {
  return page.evaluate(() => {
    const tables = document.querySelectorAll('table');
    const results = [];

    tables.forEach(table => {
      const headers = [];
      const headerRow = table.querySelector('tr');
      if (headerRow) {
        headerRow.querySelectorAll('th, td').forEach(cell => {
          headers.push(cell.innerText.trim());
        });
      }

      const rows = table.querySelectorAll('tr');
      rows.forEach((row, rowIdx) => {
        if (rowIdx === 0 && headers.length > 0) return; // Skip header row
        const cells = row.querySelectorAll('td, th');
        if (cells.length > 0) {
          const rowData = {};
          cells.forEach((cell, idx) => {
            const key = headers[idx] || `col_${idx}`;
            const text = cell.innerText.trim();
            if (text) {
              rowData[key] = text;
            }
          });
          if (Object.keys(rowData).length > 0) {
            results.push(rowData);
          }
        }
      });
    });

    // Also try to get structured data from common Hebrew permit patterns
    const permits = [];
    document.querySelectorAll('tr').forEach(row => {
      const cells = row.querySelectorAll('td');
      if (cells.length >= 5) {
        const permit = {
          מספר_בקשה: cells[0]?.innerText?.trim() || '',
          מספר_תיק: cells[1]?.innerText?.trim() || '',
          סטטוס: cells[2]?.innerText?.trim() || '',
          כתובת: cells[3]?.innerText?.trim() || '',
          מקרקעין: cells[4]?.innerText?.trim() || '',
          שם_מבקש: cells[5]?.innerText?.trim() || '',
          תאור: cells[6]?.innerText?.trim() || ''
        };
        if (permit.מספר_בקשה && permit.מספר_בקשה !== 'מספר בקשה') {
          permits.push(permit);
        }
      }
    });

    // Return generic text if no structured data found
    if (permits.length === 0 && results.length === 0) {
      const mainContent = document.querySelector('main, article, #content, .content');
      if (mainContent) {
        return { text: mainContent.innerText.trim().slice(0, 10000) };
      }
      return { text: document.body.innerText.trim().slice(0, 10000) };
    }

    return permits.length > 0 ? permits : results;
  });
}

export async function extractContent(query, format = 'text') {
  const { stagehand, page } = await initBrowser();
  const breaker = getExtractionCircuitBreaker(stagehand);

  try {
    // Try Stagehand extraction with circuit breaker
    const result = await withRetry(
      async () => {
        const extracted = await breaker.fire(query);

        // Check if fallback was used
        if (extracted?._fallback) {
          throw new Error('Circuit breaker in fallback mode');
        }

        return extracted;
      },
      { maxRetries: 2, timeoutMs: EXTRACTION_TIMEOUT_MS }
    );

    if (format === 'json') {
      return JSON.stringify(result, null, 2);
    }

    if (typeof result === 'object') {
      return JSON.stringify(result, null, 2);
    }

    return String(result);
  } catch (err) {
    console.log(`[Extract] Stagehand failed (${err.message}), using fallback extraction`);

    // Fallback: Use native Playwright extraction with graceful degradation
    const tableData = await gracefulDegradation(
      () => fallbackTableExtraction(page),
      { error: 'Could not extract data', message: err.message },
      (fallbackErr) => console.log(`[Extract] Fallback also failed: ${fallbackErr.message}`)
    );

    return JSON.stringify(tableData, null, 2);
  }
}

/**
 * Click on an element described in natural language
 */
export async function clickElement(description) {
  const { stagehand } = await initBrowser();

  await stagehand.act({
    action: `לחץ על ${description}`
  });

  await page.waitForTimeout(500);

  return {
    success: true,
    message: `לחצתי על: ${description}`
  };
}

/**
 * Fill a form field
 */
export async function fillForm(fieldDescription, value) {
  const { stagehand } = await initBrowser();

  await stagehand.act({
    action: `הקלד "${value}" בשדה ${fieldDescription}`
  });

  return {
    success: true,
    message: `מילאתי "${value}" בשדה: ${fieldDescription}`
  };
}

/**
 * Scroll the page
 */
export async function scrollPage(direction = 'down', amount = 500) {
  const { page } = await initBrowser();

  if (direction === 'down') {
    await page.evaluate((amt) => window.scrollBy(0, amt), amount);
  } else {
    await page.evaluate((amt) => window.scrollBy(0, -amt), amount);
  }

  await page.waitForTimeout(300);

  return {
    success: true,
    message: `גללתי ${direction === 'down' ? 'למטה' : 'למעלה'}`
  };
}

/**
 * Take a screenshot
 */
export async function takeScreenshot(filename = null) {
  const { page } = await initBrowser();

  if (!filename) {
    filename = `screenshot_${Date.now()}.png`;
  }

  if (!filename.endsWith('.png')) {
    filename += '.png';
  }

  const sanitized = filename.replace(/[^a-zA-Z0-9._-]/g, '_');
  const filepath = path.join(SCREENSHOTS_DIR, sanitized);

  await page.screenshot({
    path: filepath,
    fullPage: false
  });

  return {
    success: true,
    filename: `screenshots/${sanitized}`,
    message: `צילום מסך נשמר: ${sanitized}`
  };
}

/**
 * Get all visible text from the page
 */
export async function getPageText() {
  const { page } = await initBrowser();

  const text = await page.evaluate(() => {
    // Remove scripts and styles
    const clone = document.body.cloneNode(true);
    clone.querySelectorAll('script, style, nav, footer, header').forEach(el => el.remove());
    return clone.innerText.replace(/\s+/g, ' ').trim();
  });

  // Truncate if too long
  return text.length > 15000 ? text.slice(0, 15000) + '...[נקטע]' : text;
}

/**
 * Get all links from the page
 */
export async function getPageLinks() {
  const { page } = await initBrowser();

  const links = await page.evaluate(() => {
    return Array.from(document.querySelectorAll('a[href]'))
      .map(a => ({
        text: a.innerText.trim().slice(0, 100),
        url: a.href
      }))
      .filter(l => l.url.startsWith('http') && l.text.length > 0)
      .slice(0, 50);
  });

  return links;
}

/**
 * Wait for an element
 */
export async function waitForElement(description, timeout = 10000) {
  const { stagehand } = await initBrowser();

  try {
    await stagehand.act({
      action: `המתן עד שתראה ${description}`,
      timeout
    });
    return { success: true, message: `נמצא: ${description}` };
  } catch (err) {
    return { success: false, message: `לא נמצא: ${description}` };
  }
}

/**
 * Observe the page to understand what's visible
 */
export async function observePage() {
  const { stagehand, page } = await initBrowser();

  const observation = await stagehand.observe({
    instruction: 'תאר מה אתה רואה בדף הזה בעברית. מה האלמנטים העיקריים? מה ניתן ללחוץ עליו?'
  });

  const currentUrl = page.url();
  const title = await page.title();

  return {
    url: currentUrl,
    title,
    observation
  };
}

/**
 * Analyze form fields on the current page to understand what inputs are available
 */
export async function analyzeFormFields() {
  const { page } = await initBrowser();

  const formData = await page.evaluate(() => {
    const forms = [];

    // Find all forms
    document.querySelectorAll('form').forEach((form, formIndex) => {
      const formInfo = {
        index: formIndex,
        id: form.id || null,
        name: form.name || null,
        action: form.action || null,
        method: form.method || 'GET',
        fields: []
      };

      // Get all input fields
      form.querySelectorAll('input, select, textarea').forEach(field => {
        const fieldInfo = {
          type: field.type || field.tagName.toLowerCase(),
          name: field.name || null,
          id: field.id || null,
          placeholder: field.placeholder || null,
          label: null,
          required: field.required,
          value: field.value || null,
          options: []
        };

        // Try to find associated label
        if (field.id) {
          const label = document.querySelector(`label[for="${field.id}"]`);
          if (label) {
            fieldInfo.label = label.innerText.trim();
          }
        }

        // For select fields, get options
        if (field.tagName === 'SELECT') {
          field.querySelectorAll('option').forEach(opt => {
            fieldInfo.options.push({
              value: opt.value,
              text: opt.innerText.trim(),
              selected: opt.selected
            });
          });
        }

        formInfo.fields.push(fieldInfo);
      });

      forms.push(formInfo);
    });

    // Also find standalone inputs not in forms
    const standaloneInputs = [];
    document.querySelectorAll('input:not(form input), select:not(form select), textarea:not(form textarea)').forEach(field => {
      const fieldInfo = {
        type: field.type || field.tagName.toLowerCase(),
        name: field.name || null,
        id: field.id || null,
        placeholder: field.placeholder || null,
        label: null,
        value: field.value || null,
        options: []
      };

      // Try to find label by proximity
      const parent = field.closest('div, td, li');
      if (parent) {
        const nearbyLabel = parent.querySelector('label, span, strong');
        if (nearbyLabel) {
          fieldInfo.label = nearbyLabel.innerText.trim();
        }
      }

      if (field.tagName === 'SELECT') {
        field.querySelectorAll('option').forEach(opt => {
          fieldInfo.options.push({
            value: opt.value,
            text: opt.innerText.trim()
          });
        });
      }

      standaloneInputs.push(fieldInfo);
    });

    return { forms, standaloneInputs };
  });

  return formData;
}

/**
 * Scrape paginated results - goes through all pages and collects data
 */
export async function scrapePaginatedResults(options = {}) {
  const { page, stagehand } = await initBrowser();

  const {
    maxPages = 10,
    extractInstruction = 'חלץ את כל הנתונים מהטבלה',
    nextButtonSelector = null,
    delayBetweenPages = 1500,
    autoCollectDetails = false,
    detailExtractInstruction = 'חלץ את כל המידע מהדף'
  } = options;

  const allResults = [];
  const allDetailLinks = [];
  const seenDataHashes = new Set(); // Track unique rows to avoid duplicates
  let currentPage = 1;
  let hasNextPage = true;
  let lastPageContentHash = null;
  let consecutiveErrors = 0;
  const MAX_CONSECUTIVE_ERRORS = 3;

  console.log(`[Pagination] Starting paginated scrape, max ${maxPages} pages, autoCollectDetails=${autoCollectDetails}`);

  // Helper to create a simple hash of row data
  const hashRow = (row) => {
    const values = Object.values(row).filter(v => typeof v === 'string' && !v.startsWith('http')).join('|');
    return values;
  };

  // Helper function to extract data with retry
  const extractPageData = async (retries = 3) => {
    for (let attempt = 1; attempt <= retries; attempt++) {
      try {
        // Wait for page to be stable before extraction
        await page.waitForLoadState('domcontentloaded').catch(() => { });
        await page.waitForTimeout(500);

        const pageData = await page.evaluate(() => {
          const results = [];
          const detailLinksFound = [];
          const tables = document.querySelectorAll('table');

          tables.forEach(table => {
            const headers = [];
            const headerRow = table.querySelector('tr');
            if (headerRow) {
              headerRow.querySelectorAll('th, td').forEach(cell => {
                headers.push(cell.innerText.trim());
              });
            }

            const rows = table.querySelectorAll('tr:not(:first-child)');
            rows.forEach(row => {
              const cells = row.querySelectorAll('td');
              if (cells.length > 0) {
                const rowData = {};
                let rowDetailLink = null;

                cells.forEach((cell, idx) => {
                  const key = headers[idx] || `col_${idx}`;
                  rowData[key] = cell.innerText.trim();

                  // Check for links in cell - save the first one as detail link
                  const link = cell.querySelector('a[href]');
                  if (link) {
                    rowData[`${key}_link`] = link.href;
                    if (!rowDetailLink && link.href.includes('http')) {
                      rowDetailLink = link.href;
                    }
                  }
                });

                // Store the detail link if found
                if (rowDetailLink) {
                  rowData._detailLink = rowDetailLink;
                  detailLinksFound.push(rowDetailLink);
                }

                results.push(rowData);
              }
            });
          });

          return { results, detailLinksFound };
        });

        return pageData;
      } catch (err) {
        console.log(`[Pagination] Extraction attempt ${attempt}/${retries} failed: ${err.message}`);
        if (attempt < retries) {
          // Wait longer before retry - navigation might still be in progress
          await page.waitForTimeout(1500);
        }
      }
    }
    return { results: [], detailLinksFound: [] };
  };

  while (hasNextPage && currentPage <= maxPages) {
    console.log(`[Pagination] Processing page ${currentPage}`);

    // Extract data from current page with retry
    const pageData = await extractPageData(3);

    if (pageData.results.length === 0) {
      consecutiveErrors++;
      console.log(`[Pagination] No data extracted on page ${currentPage}, consecutive errors: ${consecutiveErrors}`);
      if (consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
        console.log(`[Pagination] Too many consecutive errors, stopping`);
        hasNextPage = false;
        continue;
      }
    } else {
      consecutiveErrors = 0;
    }

    // Filter out duplicates based on content hash
    let newRowsCount = 0;
    const currentPageHashes = pageData.results.map(r => hashRow(r)).join('||');

    // Check if this is the same page content (navigation failed)
    if (lastPageContentHash && currentPageHashes === lastPageContentHash && pageData.results.length > 0) {
      console.log(`[Pagination] Page content identical to previous - pagination may have failed`);
      hasNextPage = false;
    } else if (pageData.results.length > 0) {
      lastPageContentHash = currentPageHashes;

      for (const row of pageData.results) {
        const rowHash = hashRow(row);
        if (!seenDataHashes.has(rowHash)) {
          seenDataHashes.add(rowHash);
          allResults.push(row);
          newRowsCount++;
        }
      }

      allDetailLinks.push(...pageData.detailLinksFound);
      console.log(`[Pagination] Page ${currentPage}: found ${pageData.results.length} rows (${newRowsCount} new), ${pageData.detailLinksFound.length} detail links`);
    }

    // Try to go to next page
    try {
      let nextElement = null;

      if (nextButtonSelector) {
        // Use explicit selector
        nextElement = await page.$(nextButtonSelector);
      } else {
        // Try common pagination patterns - find element but don't click inside evaluate
        const nextPatterns = ['הבא', 'הבא ❯', '>', '>>', '»', 'Next', 'next'];

        // Search for next button using XPath and CSS selectors
        for (const pattern of nextPatterns) {
          // Try exact text match first
          try {
            nextElement = await page.$(`xpath=//a[normalize-space(text())="${pattern}"] | //button[normalize-space(text())="${pattern}"] | //span[normalize-space(text())="${pattern}"]`);
            if (nextElement) break;

            // Try contains text
            nextElement = await page.$(`xpath=//a[contains(text(),"${pattern}")] | //button[contains(text(),"${pattern}")]`);
            if (nextElement) break;
          } catch {
            // XPath not supported, try alternative
          }
        }

        // Try pagination number pattern (next page number)
        if (!nextElement) {
          const nextPageNum = currentPage + 1;
          try {
            nextElement = await page.$(`xpath=//a[normalize-space(text())="${nextPageNum}"] | //span[normalize-space(text())="${nextPageNum}"]`);
          } catch { }
        }

        // Fallback: Use evaluate to find and return selector for next button
        if (!nextElement) {
          const nextSelector = await page.evaluate((pageNum) => {
            const nextPatterns = ['הבא', 'הבא ❯', '>', '>>', '»', 'Next', 'next'];

            // Try pattern matching
            for (const pattern of nextPatterns) {
              const elements = document.querySelectorAll('a, button, span, div');
              for (const el of elements) {
                const text = el.innerText?.trim();
                if (text === pattern || (text && text.includes(pattern) && text.length < 15)) {
                  // Create a unique selector for this element
                  if (el.id) return `#${el.id}`;
                  if (el.className) {
                    const classes = el.className.split(' ').filter(c => c).slice(0, 2).join('.');
                    if (classes) {
                      const selector = `${el.tagName.toLowerCase()}.${classes}`;
                      if (document.querySelectorAll(selector).length === 1) {
                        return selector;
                      }
                    }
                  }
                  // Use data attributes if available
                  const dataAttrs = Array.from(el.attributes).find(a => a.name.startsWith('data-'));
                  if (dataAttrs) {
                    return `[${dataAttrs.name}="${dataAttrs.value}"]`;
                  }
                  // Use nth-child as last resort
                  const parent = el.parentElement;
                  if (parent) {
                    const index = Array.from(parent.children).indexOf(el);
                    return `${parent.tagName.toLowerCase()} > ${el.tagName.toLowerCase()}:nth-child(${index + 1})`;
                  }
                }
              }
            }

            // Try next page number
            const nextNum = pageNum + 1;
            const numberEls = document.querySelectorAll('a, span');
            for (const el of numberEls) {
              if (el.innerText?.trim() === String(nextNum)) {
                if (el.id) return `#${el.id}`;
                const parent = el.parentElement;
                if (parent) {
                  const index = Array.from(parent.children).indexOf(el);
                  return `${parent.tagName.toLowerCase()} > ${el.tagName.toLowerCase()}:nth-child(${index + 1})`;
                }
              }
            }

            return null;
          }, currentPage);

          if (nextSelector) {
            console.log(`[Pagination] Found next button via evaluate: ${nextSelector}`);
            nextElement = await page.$(nextSelector);
          }
        }
      }

      if (nextElement) {
        console.log(`[Pagination] Found next button, clicking...`);

        // Get current URL to detect navigation
        const urlBeforeClick = page.url();

        // Click and handle navigation robustly
        try {
          // Start navigation promise before clicking
          const navigationPromise = page.waitForNavigation({
            waitUntil: 'domcontentloaded',
            timeout: 15000
          }).catch(() => null);

          // Click the element
          await nextElement.click().catch(async (clickErr) => {
            // If click fails, try JavaScript click as fallback
            console.log(`[Pagination] Standard click failed, trying JS click: ${clickErr.message}`);
            await page.evaluate(el => el.click(), nextElement).catch(() => { });
          });

          // Wait for either navigation or timeout
          await Promise.race([
            navigationPromise,
            page.waitForTimeout(delayBetweenPages + 3000)
          ]);

        } catch (navErr) {
          console.log(`[Pagination] Navigation handling: ${navErr.message || 'timeout'}`);
        }

        // Wait for page to stabilize after navigation
        await page.waitForTimeout(delayBetweenPages);

        // Try to wait for load state
        try {
          await page.waitForLoadState('domcontentloaded', { timeout: 5000 });
        } catch { }

        // Additional stabilization wait
        await page.waitForTimeout(500);

        // Check if URL changed (indicates navigation happened)
        const urlAfterClick = page.url();
        if (urlAfterClick !== urlBeforeClick) {
          console.log(`[Pagination] URL changed: ${urlBeforeClick} -> ${urlAfterClick}`);
        }

        currentPage++;
        console.log(`[Pagination] Advanced to page ${currentPage}`);
      } else {
        console.log(`[Pagination] No next button found, ending pagination`);
        hasNextPage = false;
      }
    } catch (err) {
      console.log(`[Pagination] Error finding next button:`, err.message);
      // Don't stop on single error - try again next iteration
      consecutiveErrors++;
      if (consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
        console.log(`[Pagination] Too many consecutive errors, stopping pagination`);
        hasNextPage = false;
      } else {
        // Still increment page and try again
        currentPage++;
        await page.waitForTimeout(delayBetweenPages);
      }
    }
  }

  console.log(`[Pagination] Pagination complete. Total rows: ${allResults.length} from ${currentPage} pages`);
  console.log(`[Pagination] Total detail links found: ${allDetailLinks.length}`);

  // Auto-collect details from all links if requested
  let detailsData = [];
  if (autoCollectDetails && allDetailLinks.length > 0) {
    console.log(`[Pagination] Auto-collecting details from ${allDetailLinks.length} links...`);

    // Get unique links
    const uniqueLinks = [...new Set(allDetailLinks)];
    console.log(`[Pagination] Processing ${uniqueLinks.length} unique links`);

    const detailResults = await collectDetailsFromLinks(
      uniqueLinks,
      detailExtractInstruction,
      100 // Allow up to 100 links
    );

    detailsData = detailResults.results;
    console.log(`[Pagination] Details collected: ${detailResults.successful}/${detailResults.total} successful`);

    // Merge detail data back into main results
    const linkToDetailMap = new Map();
    detailsData.forEach(detail => {
      if (detail.success && detail.url) {
        linkToDetailMap.set(detail.url, detail.data);
      }
    });

    // Enrich main results with detail data
    allResults.forEach(result => {
      if (result._detailLink && linkToDetailMap.has(result._detailLink)) {
        const details = linkToDetailMap.get(result._detailLink);
        // Merge detail fields into result (prefix with detail_ to avoid conflicts)
        for (const [key, value] of Object.entries(details)) {
          if (!result.hasOwnProperty(key)) {
            result[key] = value;
          } else {
            result[`פרטים_${key}`] = value;
          }
        }
      }
      // Remove internal _detailLink field
      delete result._detailLink;
    });
  }

  return {
    totalPages: currentPage,
    totalResults: allResults.length,
    detailsCollected: detailsData.length,
    results: allResults,
    detailLinks: allDetailLinks
  };
}

/**
 * Navigate to a detail link and extract information
 */
export async function getDetailFromLink(url, extractInstruction = 'חלץ את כל המידע מהדף') {
  const { page, stagehand } = await initBrowser();
  const originalUrl = page.url();

  console.log(`[Detail] Navigating to: ${url}`);

  try {
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 30000 });
    await page.waitForTimeout(1000);

    // Use comprehensive fallback extraction directly (Stagehand's extract has compatibility issues)
    let result = await page.evaluate(() => {
      const data = {};

      // 1. Extract key-value pairs from tables (most common pattern for permit details)
      document.querySelectorAll('tr').forEach(row => {
        const cells = row.querySelectorAll('th, td');
        if (cells.length === 2) {
          const key = cells[0].innerText.trim().replace(/[:：]/g, '');
          const value = cells[1].innerText.trim();
          if (key && value && key.length < 100 && value.length < 1000) {
            data[key] = value;
          }
        }
        // Handle rows with label in first cell
        if (cells.length >= 2) {
          const firstCell = cells[0].innerText.trim();
          if (firstCell.endsWith(':') || firstCell.endsWith('：')) {
            const key = firstCell.replace(/[:：]/g, '');
            const value = cells[1].innerText.trim();
            if (key && value) {
              data[key] = value;
            }
          }
        }
      });

      // 2. Definition lists
      document.querySelectorAll('dl').forEach(dl => {
        const dts = dl.querySelectorAll('dt');
        const dds = dl.querySelectorAll('dd');
        dts.forEach((dt, i) => {
          if (dds[i]) {
            const key = dt.innerText.trim().replace(/[:：]/g, '');
            const value = dds[i].innerText.trim();
            if (key && value) {
              data[key] = value;
            }
          }
        });
      });

      // 3. Labeled divs and spans (common in modern web apps)
      const labelSelectors = [
        '[class*="field"]', '[class*="row"]', '[class*="item"]',
        '[class*="detail"]', '[class*="info"]', '[class*="data"]',
        '[class*="label"]', '[class*="value"]'
      ];

      document.querySelectorAll(labelSelectors.join(', ')).forEach(el => {
        const label = el.querySelector('label, .label, strong, b, span[class*="label"]');
        const valueEl = el.querySelector('.value, span:not(.label), p, input, select, textarea');
        if (label && valueEl) {
          const key = label.innerText.trim().replace(/[:：]/g, '');
          let value = valueEl.value || valueEl.innerText.trim();
          if (key && value && key !== value) {
            data[key] = value;
          }
        }
      });

      // 4. Look for specific permit application patterns
      const patterns = ['מספר בקשה', 'סטטוס', 'כתובת', 'גוש', 'חלקה', 'מבקש', 'תיאור', 'תאריך'];
      patterns.forEach(pattern => {
        if (!data[pattern]) {
          // Try to find by text content
          const elements = document.evaluate(
            `//*[contains(text(), '${pattern}')]`,
            document, null, XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null
          );
          for (let i = 0; i < elements.snapshotLength; i++) {
            const el = elements.snapshotItem(i);
            const text = el.innerText.trim();
            const match = text.match(new RegExp(`${pattern}[:\\s]*(.+)`, 'i'));
            if (match && match[1]) {
              data[pattern] = match[1].trim();
              break;
            }
            // Check next sibling or parent's next sibling
            const nextEl = el.nextElementSibling || el.parentElement?.nextElementSibling;
            if (nextEl) {
              const nextText = nextEl.innerText?.trim();
              if (nextText && nextText.length < 500) {
                data[pattern] = nextText;
                break;
              }
            }
          }
        }
      });

      // 5. Extract page title as fallback identifier
      if (Object.keys(data).length === 0) {
        const title = document.title || document.querySelector('h1, h2, h3')?.innerText;
        if (title) {
          data['כותרת'] = title.trim();
        }
        // Get main content text as description
        const mainContent = document.querySelector('main, article, .content, #content, .main');
        if (mainContent) {
          data['תוכן'] = mainContent.innerText.slice(0, 500).trim();
        }
      }

      return data;
    });

    console.log(`[Detail] Extracted ${Object.keys(result).length} fields from: ${url}`);

    // Go back to original page
    await page.goto(originalUrl, { waitUntil: 'domcontentloaded', timeout: 30000 });

    return {
      success: true,
      url,
      data: result
    };

  } catch (err) {
    console.log(`[Detail] Error:`, err.message);
    // Try to go back
    try {
      await page.goto(originalUrl, { waitUntil: 'domcontentloaded', timeout: 30000 });
    } catch { }

    return {
      success: false,
      url,
      error: err.message
    };
  }
}

/**
 * Collect detailed data from multiple links
 */
export async function collectDetailsFromLinks(links, extractInstruction = 'חלץ את כל המידע מהדף', maxLinks = 20) {
  const results = [];
  const linksToProcess = links.slice(0, maxLinks);

  console.log(`[CollectDetails] Processing ${linksToProcess.length} links`);

  for (let i = 0; i < linksToProcess.length; i++) {
    const link = linksToProcess[i];
    const url = typeof link === 'string' ? link : link.url;

    console.log(`[CollectDetails] ${i + 1}/${linksToProcess.length}: ${url}`);

    const detail = await getDetailFromLink(url, extractInstruction);
    results.push({
      index: i + 1,
      ...detail
    });

    // Small delay between requests
    await new Promise(resolve => setTimeout(resolve, 500));
  }

  return {
    total: results.length,
    successful: results.filter(r => r.success).length,
    results
  };
}

export { OUTPUT_DIR, SCREENSHOTS_DIR };
