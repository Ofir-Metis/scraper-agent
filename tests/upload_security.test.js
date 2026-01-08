
import { test, expect } from '@playwright/test';
import { spawn } from 'child_process';
import path from 'path';
import { fileURLToPath } from 'url';
import fs from 'fs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SERVER_PATH = path.join(__dirname, '../src/server.js');
const BASE_URL = 'http://localhost:3001';
const TEST_FILES_DIR = path.join(__dirname, 'fixtures');

let serverProcess;

test.beforeAll(async () => {
    // Ensure fixtures dir exists
    if (!fs.existsSync(TEST_FILES_DIR)) {
        fs.mkdirSync(TEST_FILES_DIR, { recursive: true });
    }

    // Create a "malicious" file: Text content but named .pdf
    // Real PDF magic number is %PDF
    fs.writeFileSync(path.join(TEST_FILES_DIR, 'fake.pdf'), 'This is a text file pretending to be a PDF.');

    // Create a real PDF (minimal valid header)
    fs.writeFileSync(path.join(TEST_FILES_DIR, 'real.pdf'), '%PDF-1.4\n%...\n');

    // Create a valid TXT
    fs.writeFileSync(path.join(TEST_FILES_DIR, 'valid.txt'), 'Just a text file.');

    console.log('Starting server for upload tests...');
    serverProcess = spawn('node', [SERVER_PATH], {
        cwd: path.join(__dirname, '..'),
        env: { ...process.env, PORT: '3001' },
        stdio: 'pipe'
    });

    serverProcess.stdout.on('data', data => console.log(`[Server] ${data}`));
    serverProcess.stderr.on('data', data => console.error(`[Server Error] ${data}`));

    await new Promise(resolve => setTimeout(resolve, 3000));
});

test.afterAll(() => {
    if (serverProcess) {
        serverProcess.kill();
    }
    // Cleanup
    if (fs.existsSync(TEST_FILES_DIR)) {
        fs.rmSync(TEST_FILES_DIR, { recursive: true, force: true });
    }
});

test.describe('File Upload Security', () => {

    test('Should REJECT a fake PDF (text file with .pdf extension)', async ({ request }) => {
        const fileContent = fs.readFileSync(path.join(TEST_FILES_DIR, 'fake.pdf'));

        const response = await request.post(`${BASE_URL}/upload`, {
            multipart: {
                file: {
                    name: 'fake.pdf',
                    mimeType: 'application/pdf',
                    buffer: fileContent
                }
            }
        });

        // Current behavior (VULNERABLE): Returns 200 because it only checks extension
        // Expected behavior (SECURE): Should return 400 or 403

        console.log(`Fake PDF Upload Status: ${response.status()}`);

        // We expect this to FAIL (be 200) before we fix it, so we can verify the fix later.
        // For now, let's assert what we WANT to see after the fix.
        expect(response.status(), 'Should reject fake PDF').not.toBe(200);
    });

    test('Should ACCEPT a valid PDF', async ({ request }) => {
        const fileContent = fs.readFileSync(path.join(TEST_FILES_DIR, 'real.pdf'));

        const response = await request.post(`${BASE_URL}/upload`, {
            multipart: {
                file: {
                    name: 'real.pdf',
                    mimeType: 'application/pdf',
                    buffer: fileContent
                }
            }
        });

        expect(response.status()).toBe(200);
    });
});
