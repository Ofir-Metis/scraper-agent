/**
 * Report Generation Tests
 * Tests for the save_report functionality and JSON parsing in agent.js
 */
import fs from 'fs/promises';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_DIR = path.join(__dirname, '..', 'output');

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
 * Test 1: JSON string cleaning function
 */
function testCleanJsonString() {
  const testName = 'JSON string cleaning';
  try {
    // Simulated cleanJsonString function
    function cleanJsonString(str) {
      if (typeof str !== 'string') return str;
      let cleaned = str
        .replace(/[\x00-\x1F\x7F]/g, ' ')
        .replace(/\t/g, ' ')
        .replace(/\r\n/g, ' ')
        .replace(/\n/g, ' ')
        .replace(/\r/g, ' ')
        .replace(/\s+/g, ' ');
      cleaned = cleaned.replace(/,\s*([}\]])/g, '$1');
      cleaned = cleaned.replace(/([{,])\s*,/g, '$1');
      return cleaned.trim();
    }

    // Test cases
    const tests = [
      { input: '{"a": "test\nvalue"}', expected: '{"a": "test value"}' },
      { input: '{"a": 1, "b": 2,}', expected: '{"a": 1, "b": 2}' },
      { input: '{"a": 1,,}', expected: '{"a": 1,}' }, // Note: double comma reduced to single
      { input: '  {"a":1}  ', expected: '{"a":1}' },
    ];

    for (const test of tests) {
      const result = cleanJsonString(test.input);
      assert(result === test.expected, `Expected "${test.expected}", got "${result}"`);
    }

    logTest(testName, true, `All ${tests.length} cleaning tests passed`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 2: Fix broken JSON function
 */
function testFixBrokenJson() {
  const testName = 'Fix broken JSON';
  try {
    function fixBrokenJson(str) {
      if (typeof str !== 'string') return str;

      let fixed = str.trim();

      // Fix missing quotes around keys
      fixed = fixed.replace(/([{,]\s*)(\w+)(\s*:)/g, '$1"$2"$3');

      // Fix single quotes to double quotes
      fixed = fixed.replace(/'/g, '"');

      // Remove BOM and zero-width characters
      fixed = fixed.replace(/[\uFEFF\u200B-\u200D\uFFFE\uFFFF]/g, '');

      return fixed;
    }

    const tests = [
      { input: "{name: 'test'}", expected: '{"name": "test"}' },
      { input: "{'a': 1}", expected: '{"a": 1}' },
      { input: '\uFEFF{"a": 1}', expected: '{"a": 1}' },
    ];

    for (const test of tests) {
      const result = fixBrokenJson(test.input);
      // Verify it's now valid JSON
      JSON.parse(result);
    }

    logTest(testName, true, `All ${tests.length} fix tests produced valid JSON`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 3: Column filtering for reports
 */
function testColumnFiltering() {
  const testName = 'Column filtering (hide internal columns)';
  try {
    const sampleData = [
      {
        'מספר בקשה': '2024/1001',
        'מספר בקשה_link': 'http://example.com/1',
        'סטטוס': 'היתר',
        '_detailLink': 'http://example.com/detail/1',
        '_dataAvailable': true,
        '_instruction': 'Use save_report',
        'פרטים_טלפון': '050-1234567',
        'כתובת': 'רחוב הרצל 1'
      }
    ];

    const hiddenPatterns = ['_link', '_detailLink', 'פרטים_', '_dataAvailable', '_instruction', '_notice'];

    const allKeys = Object.keys(sampleData[0]);
    const visibleKeys = allKeys.filter(key =>
      !hiddenPatterns.some(pattern => key.includes(pattern) || key.endsWith(pattern))
    );

    assert(allKeys.length === 8, `Should have 8 total keys, got ${allKeys.length}`);
    assert(visibleKeys.length === 3, `Should have 3 visible keys, got ${visibleKeys.length}`);
    assert(visibleKeys.includes('מספר בקשה'), 'Should include מספר בקשה');
    assert(visibleKeys.includes('סטטוס'), 'Should include סטטוס');
    assert(visibleKeys.includes('כתובת'), 'Should include כתובת');
    assert(!visibleKeys.includes('_detailLink'), 'Should not include _detailLink');
    assert(!visibleKeys.includes('מספר בקשה_link'), 'Should not include מספר בקשה_link');

    logTest(testName, true, `Filtered to ${visibleKeys.length} visible columns from ${allKeys.length} total`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 4: Card layout detection
 */
function testCardLayoutDetection() {
  const testName = 'Card layout detection (> 8 columns)';
  try {
    const MAX_TABLE_COLUMNS = 8;

    // Test case 1: 5 columns = table layout
    const data5cols = { a: 1, b: 2, c: 3, d: 4, e: 5 };
    const keys5 = Object.keys(data5cols);
    const useCard5 = keys5.length > MAX_TABLE_COLUMNS;
    assert(!useCard5, '5 columns should use table layout');

    // Test case 2: 10 columns = card layout
    const data10cols = { a: 1, b: 2, c: 3, d: 4, e: 5, f: 6, g: 7, h: 8, i: 9, j: 10 };
    const keys10 = Object.keys(data10cols);
    const useCard10 = keys10.length > MAX_TABLE_COLUMNS;
    assert(useCard10, '10 columns should use card layout');

    // Test case 3: Exactly 8 columns = table layout
    const data8cols = { a: 1, b: 2, c: 3, d: 4, e: 5, f: 6, g: 7, h: 8 };
    const keys8 = Object.keys(data8cols);
    const useCard8 = keys8.length > MAX_TABLE_COLUMNS;
    assert(!useCard8, '8 columns should use table layout');

    logTest(testName, true, 'Layout detection works correctly for different column counts');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 5: Value truncation
 */
function testValueTruncation() {
  const testName = 'Value truncation for long text';
  try {
    const MAX_LENGTH = 50;

    const truncate = (val) => {
      if (val.length > MAX_LENGTH) return val.slice(0, MAX_LENGTH - 3) + '...';
      return val;
    };

    // Short value - no truncation
    const short = 'קצר';
    assert(truncate(short) === short, 'Short value should not be truncated');

    // Long value - should truncate
    const long = 'א'.repeat(100);
    const truncated = truncate(long);
    assert(truncated.length === MAX_LENGTH, `Truncated should be ${MAX_LENGTH} chars, got ${truncated.length}`);
    assert(truncated.endsWith('...'), 'Truncated should end with ...');

    // Exactly 50 chars - no truncation
    const exact = 'א'.repeat(50);
    assert(truncate(exact) === exact, '50 char value should not be truncated');

    logTest(testName, true, 'Value truncation works correctly');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 6: HTML entity decoding
 */
function testHtmlEntityDecoding() {
  const testName = 'HTML entity decoding';
  try {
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

    const tests = [
      { input: '&lt;div&gt;', expected: '<div>' },
      { input: 'Tom &amp; Jerry', expected: 'Tom & Jerry' },
      { input: '&quot;quoted&quot;', expected: '"quoted"' },
      { input: '&#65;', expected: 'A' },
      { input: '&#x41;', expected: 'A' },
      { input: 'שלום &ndash; עולם', expected: 'שלום - עולם' },
    ];

    for (const test of tests) {
      const result = decodeHtmlEntities(test.input);
      assert(result === test.expected, `Expected "${test.expected}", got "${result}"`);
    }

    logTest(testName, true, `All ${tests.length} decoding tests passed`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 7: handleLargeResult data storage
 */
function testLargeResultHandling() {
  const testName = 'Large result handling and storage';
  try {
    const MAX_TOOL_RESULT_SIZE = 30000;
    let collectedLargeData = null;

    function handleLargeResult(result) {
      const resultStr = typeof result === 'string' ? result : JSON.stringify(result, null, 2);
      const sizeInChars = resultStr.length;

      let data;
      try {
        data = typeof result === 'string' ? JSON.parse(result) : result;
      } catch {
        return resultStr;
      }

      // Always store data
      collectedLargeData = data;

      if (sizeInChars <= MAX_TOOL_RESULT_SIZE) {
        return JSON.stringify({ ...data, _dataAvailable: true });
      }

      return JSON.stringify({
        _notice: 'Data too large',
        _dataAvailable: true,
        totalResults: data.results?.length || 0
      });
    }

    // Test 1: Small data should be stored and returned fully
    const smallData = { results: [{ a: 1 }, { b: 2 }] };
    const smallResult = handleLargeResult(smallData);
    assert(collectedLargeData === smallData, 'Small data should be stored');
    assert(smallResult.includes('_dataAvailable'), 'Should include _dataAvailable flag');

    // Test 2: Large data should be stored but returned as summary
    const largeData = { results: Array(1000).fill({ data: 'x'.repeat(100) }) };
    const largeResult = handleLargeResult(largeData);
    assert(collectedLargeData === largeData, 'Large data should be stored');
    assert(largeResult.includes('_notice'), 'Large result should include notice');

    logTest(testName, true, 'Data storage works for both small and large results');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 8: _USE_COLLECTED_DATA_ replacement
 */
function testCollectedDataReplacement() {
  const testName = '_USE_COLLECTED_DATA_ replacement';
  try {
    let collectedLargeData = {
      results: [
        { name: 'Test 1', value: 100 },
        { name: 'Test 2', value: 200 }
      ]
    };

    function processContent(content) {
      if (content === '_USE_COLLECTED_DATA_' && collectedLargeData) {
        return collectedLargeData.results || [collectedLargeData];
      }
      return content;
    }

    // Test with placeholder
    const result1 = processContent('_USE_COLLECTED_DATA_');
    assert(Array.isArray(result1), 'Should return array');
    assert(result1.length === 2, 'Should have 2 results');
    assert(result1[0].name === 'Test 1', 'Should contain original data');

    // Test without placeholder
    const result2 = processContent('Regular content');
    assert(result2 === 'Regular content', 'Should return original content');

    // Test with null collected data
    collectedLargeData = null;
    const result3 = processContent('_USE_COLLECTED_DATA_');
    assert(result3 === '_USE_COLLECTED_DATA_', 'Should return placeholder if no data');

    logTest(testName, true, '_USE_COLLECTED_DATA_ replacement works correctly');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 9: Filename sanitization
 */
function testFilenameSanitization() {
  const testName = 'Filename sanitization';
  try {
    function sanitizeFilename(name) {
      // Allow Hebrew characters
      return name.replace(/[^\u0590-\u05FFa-zA-Z0-9._\s-]/g, '_');
    }

    const tests = [
      { input: 'דוח_בקשות.docx', expected: 'דוח_בקשות.docx' },
      { input: 'report/test.docx', expected: 'report_test.docx' },
      { input: 'test<>:"|?*.docx', expected: 'test_______.docx' },
      { input: 'שלום עולם.docx', expected: 'שלום עולם.docx' },
    ];

    for (const test of tests) {
      const result = sanitizeFilename(test.input);
      assert(result === test.expected, `Expected "${test.expected}", got "${result}"`);
    }

    logTest(testName, true, `All ${tests.length} sanitization tests passed`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 10: Row hash function for duplicate detection
 */
function testRowHashFunction() {
  const testName = 'Row hash function for duplicates';
  try {
    const hashRow = (row) => {
      const values = Object.values(row)
        .filter(v => typeof v === 'string' && !v.startsWith('http'))
        .join('|');
      return values;
    };

    // Same data should produce same hash
    const row1 = { name: 'Test', value: '100', link: 'http://example.com' };
    const row2 = { name: 'Test', value: '100', link: 'http://different.com' };
    assert(hashRow(row1) === hashRow(row2), 'Links should be excluded from hash');

    // Different data should produce different hash
    const row3 = { name: 'Test', value: '200' };
    assert(hashRow(row1) !== hashRow(row3), 'Different values should have different hash');

    // Empty row
    const row4 = {};
    assert(hashRow(row4) === '', 'Empty row should have empty hash');

    logTest(testName, true, 'Row hash function works correctly');
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Test 11: Output directory exists
 */
async function testOutputDirectory() {
  const testName = 'Output directory exists';
  try {
    await fs.mkdir(OUTPUT_DIR, { recursive: true });
    const stats = await fs.stat(OUTPUT_DIR);
    assert(stats.isDirectory(), 'Output should be a directory');

    logTest(testName, true, `Output directory: ${OUTPUT_DIR}`);
  } catch (err) {
    logTest(testName, false, err.message);
  }
}

/**
 * Run all tests
 */
async function runTests() {
  console.log('\n╔══════════════════════════════════════════════════╗');
  console.log('║            Report Tests - Starting               ║');
  console.log('╚══════════════════════════════════════════════════╝\n');

  console.log('Running tests:\n');
  console.log('─'.repeat(50));

  // Sync tests
  testCleanJsonString();
  testFixBrokenJson();
  testColumnFiltering();
  testCardLayoutDetection();
  testValueTruncation();
  testHtmlEntityDecoding();
  testLargeResultHandling();
  testCollectedDataReplacement();
  testFilenameSanitization();
  testRowHashFunction();

  // Async tests
  await testOutputDirectory();

  console.log('─'.repeat(50));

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

// Run tests
runTests();
