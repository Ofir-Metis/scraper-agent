import * as cheerio from 'cheerio';

/**
 * Fetches and parses content from a URL
 */
export async function fetchPage(url) {
  try {
    const response = await fetch(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (compatible; ScraperAgent/1.0)'
      }
    });

    if (!response.ok) {
      throw new Error(`HTTP ${response.status}: ${response.statusText}`);
    }

    const html = await response.text();
    return html;
  } catch (error) {
    throw new Error(`Failed to fetch ${url}: ${error.message}`);
  }
}

/**
 * Extracts text content from HTML
 */
export function extractText(html) {
  const $ = cheerio.load(html);

  // Remove scripts, styles, and other non-content elements
  $('script, style, nav, footer, header, aside').remove();

  // Get main content text
  const text = $('body').text()
    .replace(/\s+/g, ' ')
    .trim();

  return text;
}

/**
 * Extracts links from HTML
 */
export function extractLinks(html, baseUrl) {
  const $ = cheerio.load(html);
  const links = [];

  $('a[href]').each((_, el) => {
    const href = $(el).attr('href');
    const text = $(el).text().trim();

    if (href && !href.startsWith('#') && !href.startsWith('javascript:')) {
      try {
        const absoluteUrl = new URL(href, baseUrl).href;
        links.push({ url: absoluteUrl, text: text || 'No text' });
      } catch {
        // Skip invalid URLs
      }
    }
  });

  return links;
}

/**
 * Extracts specific elements using CSS selectors
 */
export function extractBySelector(html, selector) {
  const $ = cheerio.load(html);
  const results = [];

  $(selector).each((_, el) => {
    results.push({
      text: $(el).text().trim(),
      html: $(el).html()
    });
  });

  return results;
}
