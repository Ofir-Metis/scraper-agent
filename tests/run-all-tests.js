#!/usr/bin/env node
/**
 * Test Runner - Runs all tests and produces a combined report
 */
import { spawn } from 'child_process';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

const testFiles = [
  { name: 'Report Tests', file: 'report.test.js' },
  { name: 'Pagination Tests', file: 'pagination.test.js' }
];

async function runTest(name, file) {
  return new Promise((resolve) => {
    console.log(`\n${'═'.repeat(60)}`);
    console.log(`  Running: ${name}`);
    console.log(`${'═'.repeat(60)}`);

    const testPath = path.join(__dirname, file);
    const proc = spawn('node', [testPath], {
      stdio: 'inherit',
      env: { ...process.env, NODE_ENV: 'test' }
    });

    proc.on('close', (code) => {
      resolve({ name, file, success: code === 0 });
    });

    proc.on('error', (err) => {
      console.error(`Error running ${name}:`, err.message);
      resolve({ name, file, success: false });
    });
  });
}

async function main() {
  console.log('\n');
  console.log('╔═══════════════════════════════════════════════════════════╗');
  console.log('║                                                           ║');
  console.log('║        🧪 Scraper Agent - Test Suite                      ║');
  console.log('║                                                           ║');
  console.log('╚═══════════════════════════════════════════════════════════╝');

  const startTime = Date.now();
  const results = [];

  for (const test of testFiles) {
    const result = await runTest(test.name, test.file);
    results.push(result);
  }

  const elapsed = ((Date.now() - startTime) / 1000).toFixed(2);
  const passed = results.filter(r => r.success).length;
  const failed = results.filter(r => !r.success).length;

  console.log('\n');
  console.log('╔═══════════════════════════════════════════════════════════╗');
  console.log('║                  Final Test Results                       ║');
  console.log('╠═══════════════════════════════════════════════════════════╣');

  for (const result of results) {
    const status = result.success ? '✅ PASS' : '❌ FAIL';
    console.log(`║  ${status}  ${result.name.padEnd(45)}║`);
  }

  console.log('╠═══════════════════════════════════════════════════════════╣');
  console.log(`║  Test Suites:  ${passed} passed, ${failed} failed                        ║`);
  console.log(`║  Time:         ${elapsed}s                                       ║`);
  console.log('╚═══════════════════════════════════════════════════════════╝');

  if (failed > 0) {
    console.log('\n⚠️  Some tests failed. Please review the output above.');
    process.exit(1);
  } else {
    console.log('\n✅ All tests passed!');
    process.exit(0);
  }
}

main().catch(err => {
  console.error('Test runner error:', err);
  process.exit(1);
});
