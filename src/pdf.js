/**
 * PDF Generation Module
 * Creates professional PDF documents with styled tables and Hebrew support
 * Uses pdfkit for direct PDF generation
 */

import PDFDocument from 'pdfkit';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_DIR = path.join(__dirname, '..', 'output');

// Brand colors (matching Word template)
const COLORS = {
    primary: '#2563EB',
    primaryDark: '#1D4ED8',
    secondary: '#64748B',
    accent: '#10B981',
    textDark: '#1F2937',
    textLight: '#FFFFFF',
    borderLight: '#E5E7EB',
    rowEven: '#F8FAFC',
    rowOdd: '#FFFFFF'
};

// Page configuration
const PAGE_CONFIG = {
    size: 'A4',
    margins: {
        top: 72,
        bottom: 72,
        left: 54,
        right: 54
    }
};

/**
 * Create a styled PDF document with data
 * @param {object} options - PDF options
 * @returns {Promise<string>} Path to generated PDF
 */
export async function createPdfReport(options) {
    const {
        title = 'דוח נתונים',
        data = [],
        visibleKeys = [],
        filename = null
    } = options;

    await fs.promises.mkdir(OUTPUT_DIR, { recursive: true });

    const pdfFilename = filename || `${title}_${Date.now()}.pdf`;
    const sanitizedFilename = pdfFilename.replace(/[^a-zA-Z0-9._\u0590-\u05FF\s-]/g, '_');
    const filepath = path.join(OUTPUT_DIR, sanitizedFilename);

    return new Promise((resolve, reject) => {
        try {
            const doc = new PDFDocument({
                ...PAGE_CONFIG,
                info: {
                    Title: title,
                    Author: 'AI Data Collection Agent',
                    Creator: 'Scraper Agent'
                }
            });

            const writeStream = fs.createWriteStream(filepath);
            doc.pipe(writeStream);

            // Format date in Hebrew style
            const now = new Date();
            const formattedDate = now.toLocaleDateString('he-IL', {
                year: 'numeric',
                month: 'long',
                day: 'numeric'
            });
            const formattedTime = now.toLocaleTimeString('he-IL');

            // Header with gradient line
            doc.fontSize(24)
                .fillColor(COLORS.primary)
                .text(title, { align: 'right', continued: false });

            doc.fontSize(10)
                .fillColor(COLORS.secondary)
                .text(`${formattedDate} | ${formattedTime}`, { align: 'right' });

            // Draw header line
            doc.moveTo(PAGE_CONFIG.margins.left, 100)
                .lineTo(doc.page.width - PAGE_CONFIG.margins.right, 100)
                .strokeColor(COLORS.primary)
                .lineWidth(2)
                .stroke();

            doc.moveDown(2);

            // Summary
            doc.fontSize(12)
                .fillColor(COLORS.textDark)
                .text(`סה"כ: ${data.length} רשומות`, { align: 'right' });

            doc.moveDown(1);

            // Table rendering
            if (data.length > 0 && visibleKeys.length > 0) {
                const tableTop = doc.y;
                const tableWidth = doc.page.width - PAGE_CONFIG.margins.left - PAGE_CONFIG.margins.right;
                const colWidth = tableWidth / visibleKeys.length;
                const rowHeight = 25;

                // Header row
                let x = PAGE_CONFIG.margins.left;
                let y = tableTop;

                // Draw header background
                doc.rect(x, y, tableWidth, rowHeight)
                    .fillColor(COLORS.primary)
                    .fill();

                // Header text
                visibleKeys.forEach((key, i) => {
                    const cellX = x + (i * colWidth);
                    doc.fontSize(10)
                        .fillColor(COLORS.textLight)
                        .text(key, cellX + 5, y + 7, {
                            width: colWidth - 10,
                            align: 'right'
                        });
                });

                y += rowHeight;

                // Data rows
                data.forEach((row, rowIndex) => {
                    // Check if we need a new page
                    if (y + rowHeight > doc.page.height - PAGE_CONFIG.margins.bottom) {
                        doc.addPage();
                        y = PAGE_CONFIG.margins.top;
                    }

                    // Row background
                    const bgColor = rowIndex % 2 === 0 ? COLORS.rowEven : COLORS.rowOdd;
                    doc.rect(x, y, tableWidth, rowHeight)
                        .fillColor(bgColor)
                        .fill();

                    // Row border
                    doc.rect(x, y, tableWidth, rowHeight)
                        .strokeColor(COLORS.borderLight)
                        .lineWidth(0.5)
                        .stroke();

                    // Cell values
                    visibleKeys.forEach((key, i) => {
                        const cellX = x + (i * colWidth);
                        const value = String(row[key] || '').slice(0, 50); // Truncate long values

                        doc.fontSize(9)
                            .fillColor(COLORS.textDark)
                            .text(value, cellX + 5, y + 7, {
                                width: colWidth - 10,
                                align: 'right'
                            });
                    });

                    y += rowHeight;
                });
            }

            // Footer on each page
            const addFooter = (pageNum, totalPages) => {
                doc.fontSize(8)
                    .fillColor(COLORS.secondary)
                    .text(
                        `נוצר באמצעות סוכן איסוף מידע AI  |  עמוד ${pageNum}`,
                        PAGE_CONFIG.margins.left,
                        doc.page.height - 40,
                        { align: 'center', width: doc.page.width - PAGE_CONFIG.margins.left - PAGE_CONFIG.margins.right }
                    );
            };

            // Add footer to current page
            addFooter(1, 1);

            doc.end();

            writeStream.on('finish', () => {
                resolve(filepath);
            });

            writeStream.on('error', reject);

        } catch (error) {
            reject(error);
        }
    });
}

/**
 * Get PDF buffer for streaming
 * @param {object} options - PDF options
 * @returns {Promise<Buffer>}
 */
export async function getPdfBuffer(options) {
    const {
        title = 'דוח נתונים',
        data = [],
        visibleKeys = []
    } = options;

    return new Promise((resolve, reject) => {
        try {
            const chunks = [];
            const doc = new PDFDocument({
                ...PAGE_CONFIG,
                bufferPages: true
            });

            doc.on('data', (chunk) => chunks.push(chunk));
            doc.on('end', () => resolve(Buffer.concat(chunks)));
            doc.on('error', reject);

            // Simplified content for buffer generation
            doc.fontSize(24)
                .fillColor(COLORS.primary)
                .text(title, { align: 'right' });

            doc.moveDown();
            doc.fontSize(12)
                .fillColor(COLORS.textDark)
                .text(`סה"כ: ${data.length} רשומות`, { align: 'right' });

            if (data.length > 0) {
                doc.moveDown();
                data.forEach((row, i) => {
                    if (i > 0) doc.moveDown(0.5);
                    doc.fontSize(10)
                        .fillColor(COLORS.secondary)
                        .text(`רשומה ${i + 1}:`, { align: 'right' });

                    visibleKeys.forEach(key => {
                        const value = row[key] || '-';
                        doc.fontSize(9)
                            .fillColor(COLORS.textDark)
                            .text(`${key}: ${value}`, { align: 'right' });
                    });
                });
            }

            doc.end();

        } catch (error) {
            reject(error);
        }
    });
}

export default {
    createPdfReport,
    getPdfBuffer,
    COLORS
};
