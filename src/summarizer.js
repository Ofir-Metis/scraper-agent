/**
 * Response Summarizer Module
 * Creates concise, well-formatted responses from verbose agent outputs
 * Following UX best practices for chatbot interactions
 */

/**
 * Maximum length for key insights display
 */
const MAX_INSIGHTS = 3;
const MAX_INSIGHT_LENGTH = 150;

/**
 * Patterns that indicate key information
 */
const KEY_PATTERNS = {
    price: /(?:מחיר|עלות|₪|NIS|\$|USD|EUR|€)[\s:]*[\d,.]+/gi,
    count: /(?:סה"כ|סך הכל|נמצאו|יש)[\s:]*[\d]+/gi,
    date: /(?:תאריך|מתי|בתאריך)[\s:]*[\d]{1,2}[./\-][\d]{1,2}[./\-][\d]{2,4}/gi,
    status: /(?:סטטוס|מצב)[\s:]*[^\n,]+/gi
};

/**
 * Format a number for display (Hebrew locale)
 * @param {number} num - Number to format
 * @returns {string}
 */
export function formatNumber(num) {
    if (typeof num !== 'number') return String(num);
    return num.toLocaleString('he-IL');
}

/**
 * Truncate text with ellipsis
 * @param {string} text - Text to truncate
 * @param {number} maxLength - Maximum length
 * @returns {string}
 */
export function truncateText(text, maxLength = MAX_INSIGHT_LENGTH) {
    if (!text || text.length <= maxLength) return text;
    return text.slice(0, maxLength - 3) + '...';
}

/**
 * Extract key insights from structured data
 * @param {object[]} data - Array of data objects
 * @param {object} options - Extraction options
 * @returns {string[]} Array of insight strings
 */
export function extractKeyInsights(data, options = {}) {
    if (!Array.isArray(data) || data.length === 0) {
        return ['לא נמצאו נתונים'];
    }

    const insights = [];
    const {
        priceField = null,
        countField = null,
        maxInsights = MAX_INSIGHTS
    } = options;

    // Insight 1: Total count
    insights.push(`**סה"כ נמצאו:** ${formatNumber(data.length)} תוצאות`);

    // Insight 2: Price range if applicable
    if (priceField || hasNumericField(data)) {
        const numericField = priceField || findNumericField(data);
        if (numericField) {
            const values = data
                .map(item => parseFloat(String(item[numericField]).replace(/[^\d.]/g, '')))
                .filter(v => !isNaN(v));

            if (values.length > 0) {
                const min = Math.min(...values);
                const max = Math.max(...values);

                if (min !== max) {
                    insights.push(`**טווח ${numericField}:** ₪${formatNumber(min)} - ₪${formatNumber(max)}`);
                } else {
                    insights.push(`**${numericField}:** ₪${formatNumber(min)}`);
                }
            }
        }
    }

    // Insight 3: First few item previews
    if (data.length > 0) {
        const preview = data.slice(0, 2).map((item, i) => {
            const firstValue = Object.values(item)[0];
            return `${i + 1}. ${truncateText(String(firstValue), 50)}`;
        }).join(', ');
        insights.push(`**לדוגמה:** ${preview}`);
    }

    return insights.slice(0, maxInsights);
}

/**
 * Check if data has a numeric field
 * @param {object[]} data - Data array
 * @returns {boolean}
 */
function hasNumericField(data) {
    if (!data[0]) return false;
    return Object.values(data[0]).some(v =>
        !isNaN(parseFloat(String(v).replace(/[^\d.]/g, '')))
    );
}

/**
 * Find the first numeric field in data
 * @param {object[]} data - Data array
 * @returns {string|null}
 */
function findNumericField(data) {
    if (!data[0]) return null;
    const numericKeywords = ['מחיר', 'עלות', 'סכום', 'price', 'cost', 'amount', 'ערך'];

    // First try keyword matching
    for (const key of Object.keys(data[0])) {
        if (numericKeywords.some(kw => key.toLowerCase().includes(kw))) {
            const value = data[0][key];
            if (!isNaN(parseFloat(String(value).replace(/[^\d.]/g, '')))) {
                return key;
            }
        }
    }

    // Fallback to first numeric field
    for (const [key, value] of Object.entries(data[0])) {
        if (!isNaN(parseFloat(String(value).replace(/[^\d.]/g, '')))) {
            return key;
        }
    }

    return null;
}

/**
 * Format a summary response for the user
 * @param {object} context - Summary context
 * @returns {string} Formatted summary
 */
export function formatSummaryResponse(context) {
    const {
        title = 'תוצאות',
        data = [],
        insights = null,
        action = null,
        file = null
    } = context;

    const parts = [];

    // Title
    if (title) {
        parts.push(`## ${title}\n`);
    }

    // Key insights
    const displayInsights = insights || extractKeyInsights(data);
    if (displayInsights.length > 0) {
        parts.push(displayInsights.join('\n'));
    }

    // Action performed
    if (action) {
        parts.push(`\n✅ ${action}`);
    }

    // File generated
    if (file) {
        parts.push(`\n📄 **קובץ נשמר:** ${file}`);
    }

    return parts.join('\n');
}

/**
 * Format error response in user-friendly way
 * @param {Error|string} error - Error object or message
 * @param {string} suggestion - Suggested action
 * @returns {string}
 */
export function formatErrorResponse(error, suggestion = null) {
    const message = error.message || String(error);

    let response = `❌ **שגיאה:** ${message}`;

    if (suggestion) {
        response += `\n💡 **הצעה:** ${suggestion}`;
    }

    return response;
}

/**
 * Format table data as markdown (for chat display)
 * @param {object[]} data - Data to format
 * @param {string[]} columns - Columns to include
 * @param {number} maxRows - Maximum rows to show
 * @returns {string}
 */
export function formatMarkdownTable(data, columns = null, maxRows = 5) {
    if (!Array.isArray(data) || data.length === 0) {
        return '_אין נתונים להצגה_';
    }

    const cols = columns || Object.keys(data[0]).slice(0, 5);
    const displayData = data.slice(0, maxRows);

    // Header row
    let table = '| ' + cols.join(' | ') + ' |\n';
    table += '| ' + cols.map(() => '---').join(' | ') + ' |\n';

    // Data rows
    displayData.forEach(row => {
        table += '| ' + cols.map(col => truncateText(String(row[col] || '-'), 30)).join(' | ') + ' |\n';
    });

    if (data.length > maxRows) {
        table += `\n_...ועוד ${data.length - maxRows} תוצאות נוספות_`;
    }

    return table;
}

/**
 * Smart response summarizer - main entry point
 * @param {object} rawResponse - Raw response from tool/agent
 * @returns {string} Summarized response
 */
export function summarizeResponse(rawResponse) {
    // If already a string, return as is (likely already formatted)
    if (typeof rawResponse === 'string') {
        return rawResponse;
    }

    // Handle array of results
    if (Array.isArray(rawResponse)) {
        if (rawResponse.length === 0) {
            return 'לא נמצאו תוצאות';
        }

        const insights = extractKeyInsights(rawResponse);
        return formatSummaryResponse({
            title: 'תוצאות חיפוש',
            data: rawResponse,
            insights
        });
    }

    // Handle object response
    if (typeof rawResponse === 'object') {
        // Check for common patterns
        if (rawResponse.error) {
            return formatErrorResponse(rawResponse.error, rawResponse.suggestion);
        }

        if (rawResponse.success && rawResponse.filename) {
            return formatSummaryResponse({
                title: 'קובץ נוצר בהצלחה',
                action: rawResponse.message || `נשמר: ${rawResponse.filename}`,
                file: rawResponse.filename
            });
        }

        if (rawResponse.results) {
            return formatSummaryResponse({
                title: 'תוצאות',
                data: rawResponse.results,
                insights: extractKeyInsights(rawResponse.results)
            });
        }
    }

    // Fallback: JSON stringify with formatting
    return JSON.stringify(rawResponse, null, 2);
}

export default {
    summarizeResponse,
    extractKeyInsights,
    formatSummaryResponse,
    formatErrorResponse,
    formatMarkdownTable,
    formatNumber,
    truncateText
};
