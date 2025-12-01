/**
 * Mock Server for Testing Pagination
 * Serves paginated HTML pages that simulate a permit applications website
 */
import express from 'express';

const app = express();

// Generate mock permit data
function generatePermits(page, perPage = 5) {
  const startIndex = (page - 1) * perPage;
  const permits = [];

  for (let i = 0; i < perPage; i++) {
    const idx = startIndex + i + 1;
    permits.push({
      requestNumber: `2024/${1000 + idx}`,
      fileNumber: `TIK-${5000 + idx}`,
      status: idx % 3 === 0 ? 'היתר בניה' : (idx % 3 === 1 ? 'בקשה חדשה' : 'בבדיקה'),
      address: `רחוב הרצל ${idx}, תל אביב`,
      parcel: `גוש ${100 + (idx % 50)} חלקה ${idx % 100}`,
      applicant: `ישראל ישראלי ${idx}`,
      description: `בניית תוספת קומה ${idx}`
    });
  }

  return permits;
}

// Generate HTML page with table
function generatePage(page, totalPages = 5, perPage = 5) {
  const permits = generatePermits(page, perPage);

  const tableRows = permits.map(p => `
    <tr>
      <td><a href="/detail/${p.requestNumber}">${p.requestNumber}</a></td>
      <td>${p.fileNumber}</td>
      <td>${p.status}</td>
      <td>${p.address}</td>
      <td>${p.parcel}</td>
      <td>${p.applicant}</td>
      <td>${p.description}</td>
    </tr>
  `).join('\n');

  // Pagination links
  const paginationLinks = [];
  for (let i = 1; i <= totalPages; i++) {
    if (i === page) {
      paginationLinks.push(`<span class="current">${i}</span>`);
    } else {
      paginationLinks.push(`<a href="/permits?page=${i}">${i}</a>`);
    }
  }

  const nextLink = page < totalPages
    ? `<a href="/permits?page=${page + 1}" class="next-btn">הבא</a>`
    : '';
  const prevLink = page > 1
    ? `<a href="/permits?page=${page - 1}" class="prev-btn">הקודם</a>`
    : '';

  return `
<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
  <meta charset="UTF-8">
  <title>בקשות להיתרי בניה - עמוד ${page}</title>
  <style>
    body { font-family: Arial, sans-serif; direction: rtl; padding: 20px; }
    table { border-collapse: collapse; width: 100%; margin: 20px 0; }
    th, td { border: 1px solid #ddd; padding: 10px; text-align: right; }
    th { background: #4a90a4; color: white; }
    tr:nth-child(even) { background: #f9f9f9; }
    .pagination { margin: 20px 0; }
    .pagination a, .pagination span { margin: 0 5px; padding: 8px 12px; border: 1px solid #ddd; text-decoration: none; }
    .pagination .current { background: #4a90a4; color: white; }
    .pagination .next-btn { background: #28a745; color: white; }
    .pagination .prev-btn { background: #6c757d; color: white; }
  </style>
</head>
<body>
  <h1>בקשות להיתרי בניה</h1>
  <p>עמוד ${page} מתוך ${totalPages}</p>

  <table>
    <thead>
      <tr>
        <th>מספר בקשה</th>
        <th>מספר תיק</th>
        <th>סטטוס</th>
        <th>כתובת</th>
        <th>מקרקעין</th>
        <th>שם מבקש</th>
        <th>תיאור</th>
      </tr>
    </thead>
    <tbody>
      ${tableRows}
    </tbody>
  </table>

  <div class="pagination">
    ${prevLink}
    ${paginationLinks.join(' ')}
    ${nextLink}
  </div>
</body>
</html>
  `;
}

// Generate detail page
function generateDetailPage(requestNumber) {
  const idx = parseInt(requestNumber.split('/')[1]) - 1000;

  return `
<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
  <meta charset="UTF-8">
  <title>פרטי בקשה ${requestNumber}</title>
  <style>
    body { font-family: Arial, sans-serif; direction: rtl; padding: 20px; }
    table { border-collapse: collapse; margin: 20px 0; }
    th, td { border: 1px solid #ddd; padding: 10px; text-align: right; }
    th { background: #f0f0f0; width: 150px; }
  </style>
</head>
<body>
  <h1>פרטי בקשה ${requestNumber}</h1>

  <table>
    <tr><th>מספר בקשה</th><td>${requestNumber}</td></tr>
    <tr><th>מספר תיק</th><td>TIK-${5000 + idx}</td></tr>
    <tr><th>סטטוס</th><td>${idx % 3 === 0 ? 'היתר בניה' : (idx % 3 === 1 ? 'בקשה חדשה' : 'בבדיקה')}</td></tr>
    <tr><th>כתובת</th><td>רחוב הרצל ${idx}, תל אביב</td></tr>
    <tr><th>גוש</th><td>${100 + (idx % 50)}</td></tr>
    <tr><th>חלקה</th><td>${idx % 100}</td></tr>
    <tr><th>שם מבקש</th><td>ישראל ישראלי ${idx}</td></tr>
    <tr><th>טלפון</th><td>050-${String(1000000 + idx).slice(0, 7)}</td></tr>
    <tr><th>תיאור</th><td>בניית תוספת קומה ${idx} - פרויקט מורחב</td></tr>
    <tr><th>תאריך הגשה</th><td>01/0${(idx % 9) + 1}/2024</td></tr>
    <tr><th>שטח במ"ר</th><td>${100 + idx * 10}</td></tr>
  </table>

  <a href="/permits?page=1">חזרה לרשימה</a>
</body>
</html>
  `;
}

// Routes
app.get('/', (req, res) => {
  res.redirect('/permits?page=1');
});

app.get('/permits', (req, res) => {
  const page = parseInt(req.query.page) || 1;
  const totalPages = parseInt(req.query.totalPages) || 5;
  const perPage = parseInt(req.query.perPage) || 5;

  res.send(generatePage(page, totalPages, perPage));
});

app.get('/detail/:requestNumber(*)', (req, res) => {
  const requestNumber = req.params.requestNumber;
  res.send(generateDetailPage(requestNumber));
});

// AJAX-style pagination (returns only table body)
app.get('/api/permits', (req, res) => {
  const page = parseInt(req.query.page) || 1;
  const perPage = parseInt(req.query.perPage) || 5;
  const permits = generatePermits(page, perPage);
  res.json({ page, permits, totalPages: 5 });
});

// Start server
export function startMockServer(port = 3001) {
  return new Promise((resolve) => {
    const server = app.listen(port, () => {
      console.log(`Mock server running on http://localhost:${port}`);
      resolve(server);
    });
  });
}

// If run directly
if (process.argv[1].includes('mock-server')) {
  startMockServer(3001);
}

export default app;
