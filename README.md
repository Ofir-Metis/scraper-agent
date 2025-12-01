# Scraper Agent - Web Scraper with AI

AI-powered web scraping agent with Hebrew support. Uses GPT-4 for intelligent data extraction and supports Google Drive integration for file management.

## Features

- **AI-Powered Scraping**: Uses GPT-4 to intelligently navigate and extract data from websites
- **Browser Automation**: Built on Playwright and Stagehand for reliable web automation
- **Google Drive Integration**: Read and search files directly from your Google Drive
- **Multiple Export Formats**: Export data to Word (.docx) and Excel (.xlsx)
- **Hebrew Support**: Full RTL support for Hebrew content
- **Smart Pagination**: Automatically handles multi-page content
- **Screenshot Capture**: Visual documentation of scraped pages

## Prerequisites

- Node.js 18+
- OpenAI API key

## Installation

1. Clone the repository:
```bash
git clone https://github.com/YOUR_USERNAME/scraper-agent.git
cd scraper-agent
```

2. Install dependencies:
```bash
npm install
```

3. Create environment file:
```bash
cp .env.example .env
```

4. Edit `.env` and add your API keys:
```
OPENAI_API_KEY=your_openai_api_key_here
```

## Usage

Start the server:
```bash
npm start
```

Open your browser and navigate to `http://localhost:3000`

### Example Queries

- "Go to example.com and extract all contact information"
- "Search for product prices on this website"
- "Navigate to the about page and summarize the content"

## Google Drive Integration (Optional)

To enable Google Drive integration:

1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project
3. Enable the Google Drive API
4. Create OAuth 2.0 credentials (Web application type)
5. Add `http://localhost:3000/auth/gdrive/callback` as authorized redirect URI
6. Download the credentials and save as `google-credentials.json` in the project root
7. Add to your `.env`:
```
GOOGLE_CLIENT_ID=your_client_id
GOOGLE_CLIENT_SECRET=your_client_secret
```
8. Click "Connect to Google Drive" in the web interface

## Available Tools

The agent has access to these tools:

### Web Tools
- `navigate` - Navigate to a URL
- `extract_content` - Extract structured content from pages
- `click_element` - Click on page elements
- `fill_form` - Fill form fields
- `scroll` - Scroll the page
- `take_screenshot` - Capture screenshots

### Data Tools
- `save_report` - Save data as Word document
- `save_excel_report` - Save data as Excel spreadsheet

### Google Drive Tools (when connected)
- `gdrive_search_files` - Search files by name
- `gdrive_search_content` - Full-text search in files
- `gdrive_read_file` - Read file content
- `gdrive_list_folder` - List folder contents
- `gdrive_recent_files` - Get recently modified files

## Project Structure

```
scraper-agent/
├── src/
│   ├── server.js      # Express server and routes
│   ├── agent.js       # AI agent and tool definitions
│   ├── gdrive.js      # Google Drive integration
│   └── excel.js       # Excel export functionality
├── public/
│   └── index.html     # Web interface
├── tests/
│   ├── report.test.js
│   └── pagination.test.js
└── output/            # Generated files
```

## Testing

Run all tests:
```bash
npm test
```

## License

MIT
