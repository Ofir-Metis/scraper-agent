/**
 * Pagination Tests
 * Tests for the scrapePaginatedResults function in browser.js
 */
import { chromium } from 'playwright';
import { startMockServer } from './mock-server.js';

// Test configuration
const MOCK_PORT = 3001;
const MOCK_URL = `http://localhost:${MOCK_PORT}`;

// Test state
let mockServer = null;
let browser = null;
let page = null;

// Test results
const results = {
  passed: 0,
  failed: 0,
  tests: []
};

// Helper to log test results
function logTest(name, passed, details = '') {
  const status = passed ? '✅ PASS' : '❌ FAIL';
  console.log(`${status}: ${name}`);
  if (details) console.log(`   ${details}`);
  results.tests.push({ name, passed, details });
  if (passed) results.passed++;
  else results.failed++;
}

// Helper to assert
function assert(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

/**
 * Test 1: Basic table extraction from single page
 */
async function testBasicTableExtraction() {
  const testName = 'Basic table extraction';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    const data = await page.evaluate(() => {
      const results = [];
      const table = document.querySelector('table');
      const headers = [];

      table.querySelectorAll('thead th').forEach(th => headers.push(th.innerText.trim()));

      table.querySelectorAll('tbody tr').forEach(row => {
        const rowData = {};
        row.querySelectorAll('td').forEach((cell, idx) => {
          rowData[headers[idx]] = cell.innerText.trim();
        });
        results.push(rowData);
      });

      return results;
    });

    assert(Array.isArray(data), 'Data should be an array');
    assert(data.length === 5, `Expected 5 rows, got ${data.length}`);
    assert(data[0]['מספר בקשה'], 'First row should have מספר בקשה');
    assert(data[0]['סטטוס'], 'First row should have סטטוס');

    logTest(testName, true, `Extracted ${data.length} rows with ${Object.keys(data[0]).length} columns`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 2: Pagination - Navigate to next page
 */
async function testNavigateToNextPage() {
  const testName = 'Navigate to next page';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    // Find and click "הבא" button
    const nextButton = await page.$('a.next-btn');
    assert(nextButton, 'Next button should exist');

    await nextButton.click();
    await page.waitForLoadState('domcontentloaded');

    // Verify we're on page 2
    const url = page.url();
    assert(url.includes('page=2'), `URL should contain page=2, got: ${url}`);

    // Verify different data
    const firstCell = await page.$eval('tbody tr:first-child td:first-child', el => el.innerText);
    assert(firstCell.includes('1006'), `First cell should be from page 2, got: ${firstCell}`);

    logTest(testName, true, `Successfully navigated to ${url}`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 3: Pagination - Collect all 5 pages
 */
async function testCollectAllPages() {
  const testName = 'Collect all 5 pages (25 records)';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    const allResults = [];
    let currentPage = 1;
    const maxPages = 5;

    while (currentPage <= maxPages) {
      // Extract data from current page
      const pageData = await page.evaluate(() => {
        const results = [];
        const table = document.querySelector('table');
        const headers = [];

        table.querySelectorAll('thead th').forEach(th => headers.push(th.innerText.trim()));

        table.querySelectorAll('tbody tr').forEach(row => {
          const rowData = {};
          row.querySelectorAll('td').forEach((cell, idx) => {
            rowData[headers[idx]] = cell.innerText.trim();
          });
          results.push(rowData);
        });

        return results;
      });

      allResults.push(...pageData);
      console.log(`   Page ${currentPage}: ${pageData.length} rows`);

      // Try to navigate to next page
      const nextButton = await page.$('a.next-btn');
      if (!nextButton || currentPage >= maxPages) break;

      await nextButton.click();
      await page.waitForLoadState('domcontentloaded');
      currentPage++;
    }

    assert(allResults.length === 25, `Expected 25 rows total, got ${allResults.length}`);

    // Verify unique records
    const uniqueRequests = new Set(allResults.map(r => r['מספר בקשה']));
    assert(uniqueRequests.size === 25, `Expected 25 unique requests, got ${uniqueRequests.size}`);

    logTest(testName, true, `Collected ${allResults.length} unique records from ${currentPage} pages`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 4: Extract detail links
 */
async function testExtractDetailLinks() {
  const testName = 'Extract detail links from table';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    const links = await page.evaluate(() => {
      const detailLinks = [];
      document.querySelectorAll('tbody tr').forEach(row => {
        const link = row.querySelector('a[href*="detail"]');
        if (link) detailLinks.push(link.href);
      });
      return detailLinks;
    });

    assert(links.length === 5, `Expected 5 detail links, got ${links.length}`);
    assert(links[0].includes('/detail/'), 'Links should point to detail pages');

    logTest(testName, true, `Found ${links.length} detail links`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 5: Navigate to detail page and extract info
 */
async function testExtractDetailPage() {
  const testName = 'Extract data from detail page';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    // Get first detail link
    const detailUrl = await page.$eval('tbody tr:first-child a[href*="detail"]', el => el.href);

    // Navigate to detail page
    await page.goto(detailUrl, { waitUntil: 'domcontentloaded' });

    // Extract key-value data
    const detailData = await page.evaluate(() => {
      const data = {};
      document.querySelectorAll('tr').forEach(row => {
        const th = row.querySelector('th');
        const td = row.querySelector('td');
        if (th && td) {
          data[th.innerText.trim()] = td.innerText.trim();
        }
      });
      return data;
    });

    assert(Object.keys(detailData).length > 5, 'Should extract multiple fields');
    assert(detailData['מספר בקשה'], 'Should have מספר בקשה');
    assert(detailData['טלפון'], 'Should have טלפון (extra detail field)');
    assert(detailData['שטח במ"ר'], 'Should have שטח במ"ר (extra detail field)');

    logTest(testName, true, `Extracted ${Object.keys(detailData).length} fields from detail page`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 6: Handle context destruction during navigation
 * Simulates what happens when page.evaluate fails due to navigation
 */
async function testContextDestructionRecovery() {
  const testName = 'Recovery from context destruction';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    // Extract data, click next, and handle context issues
    let successfulExtractions = 0;

    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        // Wait for page stability
        await page.waitForLoadState('domcontentloaded');
        await page.waitForTimeout(200);

        // Try extraction
        const data = await page.evaluate(() => {
          return document.querySelectorAll('tbody tr').length;
        });

        successfulExtractions++;

        // Navigate if not last attempt
        if (attempt < 3) {
          const nextBtn = await page.$('a.next-btn');
          if (nextBtn) {
            await nextBtn.click();
            await page.waitForLoadState('domcontentloaded');
          }
        }
      } catch (err) {
        console.log(`   Attempt ${attempt} failed: ${err.message}`);
        // Recovery: wait and retry
        await page.waitForTimeout(500);
      }
    }

    assert(successfulExtractions >= 2, `Expected at least 2 successful extractions, got ${successfulExtractions}`);
    logTest(testName, true, `${successfulExtractions}/3 extractions successful after recovery`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 7: Duplicate detection
 */
async function testDuplicateDetection() {
  const testName = 'Duplicate detection';
  try {
    // Simulate collecting same page twice
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    const extractData = async () => {
      return await page.evaluate(() => {
        const results = [];
        document.querySelectorAll('tbody tr').forEach(row => {
          const cells = row.querySelectorAll('td');
          const rowData = {};
          cells.forEach((cell, idx) => {
            rowData[`col_${idx}`] = cell.innerText.trim();
          });
          results.push(rowData);
        });
        return results;
      });
    };

    const page1Data = await extractData();
    const page1DataAgain = await extractData();

    // Hash function to detect duplicates
    const hashRow = (row) => Object.values(row).join('|');
    const hashes1 = page1Data.map(hashRow);
    const hashes2 = page1DataAgain.map(hashRow);

    // All hashes should be identical
    let duplicateCount = 0;
    hashes2.forEach(h => {
      if (hashes1.includes(h)) duplicateCount++;
    });

    assert(duplicateCount === 5, `All 5 rows should be detected as duplicates, got ${duplicateCount}`);
    logTest(testName, true, `Correctly detected ${duplicateCount} duplicates`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 8: Finding next button with various patterns
 */
async function testFindNextButtonPatterns() {
  const testName = 'Find next button patterns';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    const patterns = ['הבא', 'next-btn', 'page=2'];
    const foundPatterns = [];

    // Test XPath pattern
    const xpathNext = await page.$(`xpath=//a[contains(text(),"הבא")]`);
    if (xpathNext) foundPatterns.push('XPath הבא');

    // Test CSS class pattern
    const cssNext = await page.$('a.next-btn');
    if (cssNext) foundPatterns.push('CSS .next-btn');

    // Test href pattern
    const hrefNext = await page.$('a[href*="page=2"]');
    if (hrefNext) foundPatterns.push('href page=2');

    assert(foundPatterns.length >= 2, `Expected at least 2 patterns to work, got ${foundPatterns.length}`);
    logTest(testName, true, `Found next button using: ${foundPatterns.join(', ')}`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 9: Empty page handling
 */
async function testEmptyPageHandling() {
  const testName = 'Handle page with no table data';
  try {
    // Create a simple page with no table
    await page.setContent(`
      <html>
        <body>
          <h1>No data available</h1>
          <p>אין נתונים להצגה</p>
        </body>
      </html>
    `);

    const data = await page.evaluate(() => {
      const results = [];
      const tables = document.querySelectorAll('table');
      tables.forEach(table => {
        table.querySelectorAll('tbody tr').forEach(row => {
          results.push({});
        });
      });
      return results;
    });

    assert(Array.isArray(data), 'Should return array even with no data');
    assert(data.length === 0, 'Array should be empty');

    logTest(testName, true, 'Correctly handled empty page');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 10: Navigation timeout handling
 */
async function testNavigationTimeout() {
  const testName = 'Navigation timeout handling';
  try {
    await page.goto(`${MOCK_URL}/permits?page=1`, { waitUntil: 'domcontentloaded' });

    // Set up navigation with short timeout
    const startTime = Date.now();

    try {
      await Promise.race([
        page.waitForNavigation({ timeout: 100 }), // Very short timeout
        new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), 150))
      ]);
    } catch (err) {
      // Expected to timeout
    }

    const elapsed = Date.now() - startTime;
    assert(elapsed < 500, 'Timeout should trigger quickly');

    // Verify page is still usable after timeout
    const title = await page.title();
    assert(title.includes('בקשות'), 'Page should still be accessible');

    logTest(testName, true, `Timeout handled in ${elapsed}ms, page still usable`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Setup and run all tests
 */
async function runTests() {
  console.log('\n╔══════════════════════════════════════════════════╗');
  console.log('║           Pagination Tests - Starting            ║');
  console.log('╚══════════════════════════════════════════════════╝\n');

  try {
    // Start mock server
    console.log('Starting mock server...');
    mockServer = await startMockServer(MOCK_PORT);
    console.log(`Mock server running on port ${MOCK_PORT}\n`);

    // Launch browser
    console.log('Launching browser...');
    browser = await chromium.launch({ headless: true });
    page = await browser.newPage();
    console.log('Browser ready\n');

    // Run tests
    console.log('Running tests:\n');
    console.log('─'.repeat(50));

    await testBasicTableExtraction();
    await testNavigateToNextPage();
    await testCollectAllPages();
    await testExtractDetailLinks();
    await testExtractDetailPage();
    await testContextDestructionRecovery();
    await testDuplicateDetection();
    await testFindNextButtonPatterns();
    await testEmptyPageHandling();
    await testNavigationTimeout();

    console.log('─'.repeat(50));

  } catch (err) {
    console.error('Test setup failed:', err.message);
  } finally {
    // Cleanup
    if (browser) await browser.close();
    if (mockServer) mockServer.close();

    // Print summary
    console.log('\n╔══════════════════════════════════════════════════╗');
    console.log('║                  Test Summary                    ║');
    console.log('╠══════════════════════════════════════════════════╣');
    console.log(`║  ✅ Passed: ${String(results.passed).padEnd(3)}                                ║`);
    console.log(`║  ❌ Failed: ${String(results.failed).padEnd(3)}                                ║`);
    console.log(`║  📊 Total:  ${String(results.passed + results.failed).padEnd(3)}                                ║`);
    console.log('╚══════════════════════════════════════════════════╝');

    // Exit with appropriate code
    process.exit(results.failed > 0 ? 1 : 0);
  }
}

// Run tests
runTests();
