// ================================================================
// GOOGLE APPS SCRIPT — DASHBOARD ONLY (Read-Only)
// This is SEPARATE from your form submission script
// ================================================================
//
// DEPLOYMENT INSTRUCTIONS:
// 1. Go to https://script.google.com
// 2. Click "+ New project"
// 3. Paste this ENTIRE code
// 4. Update SHEET_ID below
// 5. Save & Deploy as Web App (Anyone can access)
// 6. Copy the Web App URL -- https://script.google.com/macros/s/AKfycbwcsJhE9ylCZz39Y_8WcvSsQ6LMxWISZ0TJXmuBRwLkSmUhRZGkRqDtj-VfENLIcSDl/exec
// ================================================================

const SHEET_ID       = '1WBcr2KD9Eb4hD81QxxENkaW15IO42iLc8fNfg9YEm34'; // ← Your Sheet ID
const SHEET_TAB_NAME = 'Form Responses 1';
const PASSWORD       = 'Dhira123'; // ← Dashboard password

// ——— DASHBOARD DATA (GET) ———
function doGet(e) {
  try {
    // Check password
    const pwd = e.parameter.pwd || '';
    if (pwd !== PASSWORD) {
      return ContentService
        .createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Invalid password' 
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // Get pagination parameters
    const page = parseInt(e.parameter.page) || 1;
    const perPage = 20;
    
    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_TAB_NAME);
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify({ 
          status: 'success', 
          data: [],
          stats: { 
            total: 0, 
            today: 0, 
            month: 0, 
            pending: 0, 
            done: 0, 
            na: 0 
          },
          pagination: {
            currentPage: 1,
            totalPages: 0,
            totalRecords: 0,
            perPage: perPage
          }
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // Get all rows (skip header) - 8 columns
    const range = sheet.getRange(2, 1, lastRow - 1, 8);
    const values = range.getValues();
    
		// Calculate stats
	const now = new Date();
	const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
	const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);

	let todayCount = 0;
	let monthCount = 0;
	let pendingCount = 0;
	let doneCount = 0;
	let naCount = 0;

	// Format all data
	const allData = values.map(row => {
	  const timestamp = row[0];
	  let rowDate;
	  
	  // Handle different timestamp formats
	  if (timestamp instanceof Date) {
		rowDate = timestamp;
	  } else if (typeof timestamp === 'string') {
		// Parse Indian format: "23/2/2026, 1:06:07 am"
		// Convert to: "2/23/2026 1:06:07 AM" (US format for parsing)
		const parts = timestamp.split(',');
		if (parts.length === 2) {
		  const datePart = parts[0].trim();  // "23/2/2026"
		  const timePart = parts[1].trim();  // "1:06:07 am"
		  
		  const [day, month, year] = datePart.split('/');
		  const dateStr = `${month}/${day}/${year} ${timePart}`;
		  rowDate = new Date(dateStr);
		} else {
		  rowDate = new Date(timestamp);
		}
	  } else {
		rowDate = new Date();
	  }
	  
	  const status = (row[6] || 'P').toUpperCase();
	  
	  // Count stats
	  if (rowDate >= todayStart) todayCount++;
	  if (rowDate >= monthStart) monthCount++;
	  if (status === 'P') pendingCount++;
	  if (status === 'Y') doneCount++;
	  if (status === 'N') naCount++;
	  
	  return {
		id:        row[7] || '',
		timestamp: typeof timestamp === 'object' ? 
				   timestamp.toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }) : 
				   timestamp,
		name:      row[1] || '',
		phone:     row[3] || '',  // ← NOW INCLUDED for WhatsApp/Call
		service:   row[4] || '',
		message:   row[5] || '',
		status:    status
	  };
	});
    
    // Sort by newest first (reverse)
    allData.reverse();
    
    // Calculate pagination
    const totalRecords = allData.length;
    const totalPages = Math.ceil(totalRecords / perPage);
    const startIndex = (page - 1) * perPage;
    const endIndex = startIndex + perPage;
    
    // Get page data
    const pageData = allData.slice(startIndex, endIndex);
    
    return ContentService
      .createTextOutput(JSON.stringify({ 
        status: 'success', 
        data: pageData,
        stats: { 
          total: totalRecords,
          today: todayCount, 
          month: monthCount,
          pending: pendingCount,
          done: doneCount,
          na: naCount
        },
        pagination: {
          currentPage: page,
          totalPages: totalPages,
          totalRecords: totalRecords,
          perPage: perPage
        }
      }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ 
        status: 'error', 
        message: err.toString() 
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
