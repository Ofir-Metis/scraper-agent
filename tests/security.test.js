
import { test, expect } from '@playwright/test';
import { spawn } from 'child_process';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SERVER_PATH = path.join(__dirname, '../src/server.js');
const BASE_URL = 'http://localhost:3000';

let serverProcess;

test.beforeAll(async () => {
    console.log('Starting server for security tests...');
    serverProcess = spawn('node', [SERVER_PATH], {
        cwd: path.join(__dirname, '..'),
        env: { ...process.env, PORT: '3000' },
        stdio: 'ignore' // Ignore stdio to prevent buffer issues
    });

    // Wait for server to start (simple timeout)
    await new Promise(resolve => setTimeout(resolve, 3000));
});

test.afterAll(() => {
    if (serverProcess) {
        serverProcess.kill();
    }
});

test.describe('Security Vulnerabilities', () => {

    test('Path Traversal: Should return 403/404 for ../package.json', async ({ request }) => {
        // Attempt to read package.json which is one level up from output/somefile
        const response = await request.get(`${BASE_URL}/download/../package.json`);

        console.log(`Response status: ${response.status()}`);

        // Expect Access Denied (403) or Not Found (404) if it treats it as a file named ".." inside output
        // Our fix returns 403.
        expect(response.status()).toBe(403);

        const content = await response.text();
        expect(content).toContain('error');
    });

    test('Normal Download: Should allow accessing safe files', async ({ request }) => {
        // This assumes there might be a file, but let's just check it doesn't return 403 immediately for a valid looking path
        // If the file doesn't exist, it should return 404, NOT 403.
        const response = await request.get(`${BASE_URL}/download/safe-file.txt`);
        expect(response.status()).not.toBe(403);
        // It will likely be 404 because file doesn't exist, which is fine. 403 means our security block was too aggressive.
    });
});
