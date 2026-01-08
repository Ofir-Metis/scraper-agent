import puppeteer from 'puppeteer';

const browser = await puppeteer.launch({ headless: 'new' });
const page = await browser.newPage();
await page.setViewport({ width: 1400, height: 900 });
await page.goto('http://localhost:3000', { waitUntil: 'networkidle0' });
await page.screenshot({ path: 'screenshots/ui-screenshot.png', fullPage: false });
console.log('Screenshot saved to ui-screenshot.png');
await browser.close();
