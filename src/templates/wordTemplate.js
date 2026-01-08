/**
 * Professional Word Template Module
 * Creates styled Word documents with branded headers, tables, and footers
 * Following docx library best practices for declarative styling
 */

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
    HeadingLevel,
    PageNumber,
    Footer,
    Header,
    TextWrappingType,
    TableOfContents,
    ShadingType,
    convertInchesToTwip
} from 'docx';

// Brand colors
const COLORS = {
    primary: '2563EB',      // Blue
    primaryDark: '1D4ED8',
    secondary: '64748B',    // Slate gray
    accent: '10B981',       // Emerald
    textDark: '1F2937',
    textLight: 'FFFFFF',
    borderLight: 'E5E7EB',
    rowEven: 'F8FAFC',
    rowOdd: 'FFFFFF'
};

// Font configuration (RTL-friendly)
const FONTS = {
    primary: 'Arial',
    hebrew: 'David',
    mono: 'Courier New'
};

/**
 * Create a styled header for the document
 * @param {string} title - Document title
 * @param {Date} date - Document creation date
 * @returns {Header}
 */
export function createHeader(title, date = new Date()) {
    const formattedDate = date.toLocaleDateString('he-IL', {
        year: 'numeric',
        month: 'long',
        day: 'numeric'
    });

    return new Header({
        children: [
            new Paragraph({
                alignment: AlignmentType.RIGHT,
                spacing: { after: 200 },
                children: [
                    new TextRun({
                        text: title,
                        bold: true,
                        size: 28,
                        font: FONTS.primary,
                        color: COLORS.primary
                    }),
                    new TextRun({
                        text: `   |   ${formattedDate}`,
                        size: 20,
                        font: FONTS.primary,
                        color: COLORS.secondary
                    })
                ]
            }),
            new Paragraph({
                border: {
                    bottom: {
                        color: COLORS.primary,
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 8
                    }
                }
            })
        ]
    });
}

/**
 * Create a styled footer with page numbers
 * @returns {Footer}
 */
export function createFooter() {
    return new Footer({
        children: [
            new Paragraph({
                border: {
                    top: {
                        color: COLORS.borderLight,
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 4
                    }
                }
            }),
            new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                    new TextRun({
                        text: 'נוצר באמצעות סוכן איסוף מידע AI',
                        size: 18,
                        color: COLORS.secondary,
                        font: FONTS.primary
                    }),
                    new TextRun({
                        text: '   |   עמוד ',
                        size: 18,
                        color: COLORS.secondary
                    }),
                    new TextRun({
                        children: [PageNumber.CURRENT],
                        size: 18,
                        color: COLORS.secondary
                    }),
                    new TextRun({
                        text: ' מתוך ',
                        size: 18,
                        color: COLORS.secondary
                    }),
                    new TextRun({
                        children: [PageNumber.TOTAL_PAGES],
                        size: 18,
                        color: COLORS.secondary
                    })
                ]
            })
        ]
    });
}

/**
 * Create a styled table header row
 * @param {string[]} headers - Column headers
 * @returns {TableRow}
 */
export function createTableHeaderRow(headers) {
    return new TableRow({
        tableHeader: true,
        children: headers.map(header =>
            new TableCell({
                shading: {
                    type: ShadingType.SOLID,
                    color: COLORS.primary
                },
                margins: {
                    top: convertInchesToTwip(0.08),
                    bottom: convertInchesToTwip(0.08),
                    left: convertInchesToTwip(0.1),
                    right: convertInchesToTwip(0.1)
                },
                children: [
                    new Paragraph({
                        alignment: AlignmentType.RIGHT,
                        children: [
                            new TextRun({
                                text: header,
                                bold: true,
                                size: 22,
                                color: COLORS.textLight,
                                font: FONTS.primary
                            })
                        ]
                    })
                ]
            })
        )
    });
}

/**
 * Create a styled table data row
 * @param {string[]} cells - Cell values
 * @param {number} rowIndex - Row index for alternating colors
 * @returns {TableRow}
 */
export function createTableDataRow(cells, rowIndex) {
    const isEven = rowIndex % 2 === 0;

    return new TableRow({
        children: cells.map((cellValue, cellIndex) =>
            new TableCell({
                shading: {
                    type: ShadingType.SOLID,
                    color: isEven ? COLORS.rowEven : COLORS.rowOdd
                },
                margins: {
                    top: convertInchesToTwip(0.05),
                    bottom: convertInchesToTwip(0.05),
                    left: convertInchesToTwip(0.08),
                    right: convertInchesToTwip(0.08)
                },
                borders: {
                    bottom: {
                        color: COLORS.borderLight,
                        size: 4,
                        style: BorderStyle.SINGLE
                    }
                },
                children: [
                    new Paragraph({
                        alignment: AlignmentType.RIGHT,
                        children: [
                            new TextRun({
                                text: String(cellValue || ''),
                                size: 20,
                                color: COLORS.textDark,
                                font: FONTS.primary
                            })
                        ]
                    })
                ]
            })
        )
    });
}

/**
 * Create a styled data table
 * @param {object[]} data - Array of data objects
 * @param {string[]} visibleKeys - Keys to include as columns (in order)
 * @returns {Table}
 */
export function createStyledTable(data, visibleKeys) {
    const rows = [
        createTableHeaderRow(visibleKeys),
        ...data.map((item, index) =>
            createTableDataRow(
                visibleKeys.map(key => item[key] || ''),
                index
            )
        )
    ];

    return new Table({
        width: {
            size: 100,
            type: WidthType.PERCENTAGE
        },
        rows
    });
}

/**
 * Create title paragraph
 * @param {string} text - Title text
 * @returns {Paragraph}
 */
export function createTitle(text) {
    return new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 400, after: 200 },
        children: [
            new TextRun({
                text,
                bold: true,
                size: 36,
                color: COLORS.textDark,
                font: FONTS.primary
            })
        ]
    });
}

/**
 * Create subtitle/section heading
 * @param {string} text - Subtitle text
 * @returns {Paragraph}
 */
export function createSubtitle(text) {
    return new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 300, after: 150 },
        children: [
            new TextRun({
                text,
                bold: true,
                size: 26,
                color: COLORS.primary,
                font: FONTS.primary
            })
        ]
    });
}

/**
 * Create summary paragraph
 * @param {number} totalRecords - Number of records
 * @param {Date} generatedAt - Generation timestamp
 * @returns {Paragraph}
 */
export function createSummaryParagraph(totalRecords, generatedAt = new Date()) {
    const formattedTime = generatedAt.toLocaleString('he-IL');

    return new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 100, after: 200 },
        shading: {
            type: ShadingType.SOLID,
            color: COLORS.rowEven
        },
        children: [
            new TextRun({
                text: `סה"כ: ${totalRecords} רשומות`,
                size: 20,
                color: COLORS.secondary,
                font: FONTS.primary
            }),
            new TextRun({
                text: `   |   נוצר: ${formattedTime}`,
                size: 20,
                color: COLORS.secondary,
                font: FONTS.primary
            })
        ]
    });
}

/**
 * Create a complete styled document
 * @param {object} options - Document options
 * @param {string} options.title - Document title
 * @param {object[]} options.data - Data array
 * @param {string[]} options.visibleKeys - Keys to show as columns
 * @param {boolean} options.useCardLayout - Use card layout instead of table
 * @returns {Document}
 */
export function createStyledDocument(options) {
    const {
        title = 'דוח נתונים',
        data = [],
        visibleKeys = [],
        useCardLayout = false
    } = options;

    const now = new Date();
    const children = [
        createTitle(title),
        createSummaryParagraph(data.length, now)
    ];

    if (useCardLayout) {
        // Card layout for many columns
        data.forEach((item, index) => {
            children.push(
                createSubtitle(`רשומה ${index + 1}`),
                ...visibleKeys.map(key =>
                    new Paragraph({
                        alignment: AlignmentType.RIGHT,
                        spacing: { before: 50 },
                        children: [
                            new TextRun({
                                text: `${key}: `,
                                bold: true,
                                size: 20,
                                color: COLORS.textDark
                            }),
                            new TextRun({
                                text: String(item[key] || '-'),
                                size: 20,
                                color: COLORS.secondary
                            })
                        ]
                    })
                )
            );
        });
    } else {
        // Table layout
        if (data.length > 0) {
            children.push(createStyledTable(data, visibleKeys));
        }
    }

    return new Document({
        sections: [{
            properties: {
                page: {
                    margin: {
                        top: convertInchesToTwip(0.75),
                        right: convertInchesToTwip(0.75),
                        bottom: convertInchesToTwip(0.75),
                        left: convertInchesToTwip(0.75)
                    }
                }
            },
            headers: {
                default: createHeader(title, now)
            },
            footers: {
                default: createFooter()
            },
            children
        }]
    });
}

/**
 * Generate Word document buffer from data
 * @param {object} options - Generation options
 * @returns {Promise<Buffer>}
 */
export async function generateWordDocument(options) {
    const doc = createStyledDocument(options);
    return Packer.toBuffer(doc);
}

export default {
    createStyledDocument,
    generateWordDocument,
    createHeader,
    createFooter,
    createStyledTable,
    createTitle,
    createSubtitle,
    COLORS,
    FONTS
};
