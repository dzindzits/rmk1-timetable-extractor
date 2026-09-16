// XLSX Parser from scratch using JSZip and XML parsing
// XLSX files are just ZIP archives containing XML files

const fileInput = document.getElementById('file');
const statusEl = document.getElementById('status');
const outputEl = document.getElementById('output');

function setStatus(msg, isError = false) {
  statusEl.textContent = msg;
  statusEl.style.color = isError ? 'crimson' : 'inherit';
}

// Parse XLSX file manually
async function parseXLSX(arrayBuffer) {
  // XLSX is a ZIP file containing XML files
  // We'll use JSZip to extract and read the XML
  
  if (typeof JSZip === 'undefined') {
    await loadJSZip();
  }
  
  const zip = await JSZip.loadAsync(arrayBuffer);
  console.log('ZIP loaded, files:', Object.keys(zip.files));
  
  // Read the shared strings (if they exist)
  let sharedStrings = [];
  const sharedStringsFile = zip.file('xl/sharedStrings.xml');
  if (sharedStringsFile) {
    const sharedStringsXML = await sharedStringsFile.async('text');
    sharedStrings = parseSharedStrings(sharedStringsXML);
    console.log('Shared strings loaded:', sharedStrings.length);
  }
  
  // Read the first worksheet
  const sheet1File = zip.file('xl/worksheets/sheet1.xml');
  if (!sheet1File) {
    console.error('Available files:', Object.keys(zip.files));
    throw new Error('No sheet1.xml found in workbook');
  }
  
  const sheetXML = await sheet1File.async('text');
  console.log('Sheet XML length:', sheetXML.length);
  const { rows, mergedCells } = parseSheet(sheetXML, sharedStrings);
  console.log('Parsed rows:', rows.length, 'Merged cells:', mergedCells.length);
  
  return { rows, mergedCells };
}

function parseSharedStrings(xml) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, 'text/xml');
  const siNodes = doc.querySelectorAll('si');
  
  return Array.from(siNodes).map(si => {
    // Check for rich text (formatted text with multiple <r> elements)
    const rNodes = si.querySelectorAll('r > t');
    if (rNodes.length > 0) {
      // Rich text: separate main text from location (formatted text)
      const textParts = Array.from(rNodes).map(t => t.textContent.trim()).filter(t => t);
      
      if (textParts.length > 1) {
        // First part is main text, rest is location
        return {
          text: textParts[0],
          location: textParts.slice(1).join(' ')
        };
      }
      
      // Single text part
      return { text: textParts[0] || '', location: '' };
    }
    
    // Plain text: single <t> node
    const tNode = si.querySelector('t');
    return { text: tNode ? tNode.textContent.trim() : '', location: '' };
  });
}

function parseSheet(xml, sharedStrings) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, 'text/xml');
  const rowNodes = doc.querySelectorAll('row');
  
  // Parse merged cells
  const mergedCells = [];
  const mergeCellNodes = doc.querySelectorAll('mergeCell');
  mergeCellNodes.forEach(node => {
    const ref = node.getAttribute('ref');
    if (ref) {
      mergedCells.push(parseMergeRange(ref));
    }
  });
  
  const rows = [];
  
  rowNodes.forEach(rowNode => {
    const rowIndex = parseInt(rowNode.getAttribute('r')) - 1;
    const cells = rowNode.querySelectorAll('c');
    const row = [];

    console.log(`Processing row ${rowIndex} with ${cells.length} cells`, cells);
    
    cells.forEach(cell => {
      const cellRef = cell.getAttribute('r');
      const colIndex = cellRefToIndex(cellRef);
      const cellType = cell.getAttribute('t');
      const vNode = cell.querySelector('v');
      
      let value = '';
      let location = '';
      
      if (vNode) {
        if (cellType === 's') {
          // Shared string reference
          const stringIndex = parseInt(vNode.textContent);
          const stringData = sharedStrings[stringIndex];
          if (stringData) {
            value = stringData.text || '';
            location = stringData.location || '';
          }
        } else {
          value = vNode.textContent;
        }
      }
      
      // Pad row with empty cells if needed
      while (row.length < colIndex) {
        row.push({ text: '', location: '' });
      }
      row[colIndex] = { text: value, location: location.replace(/\s+/g, ' ').trim() };
    });
    
    console.log(`Parsed row ${rowIndex}:`, row);
    rows[rowIndex] = row;
  });
  
  // Fill in merged cells
  mergedCells.forEach(merge => {
    const { startRow, startCol, endRow, endCol } = merge;
    const value = rows[startRow] && rows[startRow][startCol] || { text: '', location: '' };
    
    for (let r = startRow; r <= endRow; r++) {
      if (!rows[r]) continue;
      for (let c = startCol; c <= endCol; c++) {
        if (r === startRow && c === startCol) continue; // Skip the original cell
        while (rows[r].length <= c) rows[r].push({ text: '', location: '' });
        rows[r][c] = value;
      }
    }
  });
  
  return { rows: rows.filter(r => r), mergedCells }; // Remove undefined rows
}

function parseMergeRange(ref) {
  // Parse "A1:A5" into { startRow: 0, startCol: 0, endRow: 4, endCol: 0 }
  const [start, end] = ref.split(':');
  return {
    startRow: cellRefToRowIndex(start),
    startCol: cellRefToIndex(start),
    endRow: cellRefToRowIndex(end),
    endCol: cellRefToIndex(end)
  };
}

function cellRefToRowIndex(ref) {
  // Extract row number from "A1" -> 0 (0-indexed)
  const rowNum = ref.replace(/[A-Z]/g, '');
  return parseInt(rowNum) - 1;
}

function cellRefToIndex(ref) {
  // Convert "A1" -> 0, "B1" -> 1, etc.
  const col = ref.replace(/[0-9]/g, '');
  let index = 0;
  for (let i = 0; i < col.length; i++) {
    index = index * 26 + (col.charCodeAt(i) - 64);
  }
  return index - 1;
}

async function loadJSZip() {
  // Load JSZip library dynamically
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
    script.onload = resolve;
    script.onerror = reject;
    document.head.appendChild(script);
  });
}

function extractDateMapping(rows) {
  // Extract dates from row 4 (index 3) and map to day names
  // The date range format is "24.11.2025.-28.11.2025." covering multiple days
  const dayNames = ['pirmdiena', 'otrdiena', 'trešdiena', 'ceturtdiena', 'piektdiena', 'sestdiena', 'svētdiena'];
  const dateMapping = {};
  
  if (rows.length < 5) {
    console.log('Not enough rows to extract date mapping');
    return dateMapping;
  }
  
  const dateRow = rows[3]; // Row 4 (0-indexed)
  console.log('Date row (row 4):', dateRow);
  
  // Find the date range in row 4
  let dateRangeText = '';
  for (const cell of dateRow) {
    const cellText = (cell?.text || '').trim();
    if (cellText && /\d+\.\d+\.\d+/.test(cellText)) {
      dateRangeText = cellText;
      console.log(`Found date range: "${dateRangeText}"`);
      break;
    }
  }
  
  if (!dateRangeText) {
    console.log('No date range found in row 4');
    return dateMapping;
  }
  
  // Parse date range "24.11.2025.-28.11.2025." or "24.11.2025-28.11.2025"
  const dateRangeMatch = dateRangeText.match(/(\d{1,2})\.(\d{1,2})\.(\d{4}).*?(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  
  if (!dateRangeMatch) {
    console.log('Could not parse date range format');
    return dateMapping;
  }
  
  const startDay = parseInt(dateRangeMatch[1]);
  const startMonth = parseInt(dateRangeMatch[2]) - 1; // JS months are 0-indexed
  const startYear = parseInt(dateRangeMatch[3]);
  const endDay = parseInt(dateRangeMatch[4]);
  const endMonth = parseInt(dateRangeMatch[5]) - 1;
  const endYear = parseInt(dateRangeMatch[6]);
  
  const startDate = new Date(startYear, startMonth, startDay);
  const endDate = new Date(endYear, endMonth, endDay);
  
  console.log(`Parsed date range: ${startDate.toLocaleDateString()} to ${endDate.toLocaleDateString()}`);
  
  // Generate array of dates in the range
  const datesInRange = [];
  const currentDate = new Date(startDate);
  
  while (currentDate <= endDate) {
    datesInRange.push({
      date: new Date(currentDate),
      formatted: `${String(currentDate.getDate()).padStart(2, '0')}.${String(currentDate.getMonth() + 1).padStart(2, '0')}.${currentDate.getFullYear()}`
    });
    currentDate.setDate(currentDate.getDate() + 1);
  }
  
  console.log(`Generated ${datesInRange.length} dates in range:`, datesInRange.map(d => d.formatted));
  
  // Find all UNIQUE day names in column 0 in order (skip duplicates from merged cells)
  const daysInOrder = [];
  const seenDays = new Set();
  
  rows.forEach((row, rowIdx) => {
    if (rowIdx < 4) return; // Skip header rows
    
    const firstCellText = (row[0]?.text || '').trim().toLowerCase();
    const foundDay = dayNames.find(day => firstCellText.includes(day));
    
    if (foundDay) {
      const originalDayText = (row[0]?.text || '').trim();
      
      // Only add if we haven't seen this exact day text before
      if (!seenDays.has(originalDayText)) {
        daysInOrder.push(originalDayText);
        seenDays.add(originalDayText);
        console.log(`Found NEW day "${originalDayText}" at row ${rowIdx}`);
      } else {
        console.log(`Skipping duplicate day "${originalDayText}" at row ${rowIdx}`);
      }
    }
  });
  
  console.log(`Found ${daysInOrder.length} unique days:`, daysInOrder);
  
  // Map each day to its corresponding date in sequence
  daysInOrder.forEach((dayName, index) => {
    if (index < datesInRange.length) {
      dateMapping[dayName] = datesInRange[index].formatted;
      console.log(`✓ Mapped "${dayName}" → "${datesInRange[index].formatted}"`);
    } else {
      console.log(`✗ No date available for "${dayName}" (index ${index})`);
    }
  });
  
  console.log('Final date mapping:', dateMapping);
  return dateMapping;
}

function groupRowsByDay(rows, dateMapping = {}) {
  // Simple grouping: just collect rows by day without any merging or exclusion
  // Use dates from dateMapping if available, otherwise use day names
  const dayNames = ['pirmdiena', 'otrdiena', 'trešdiena', 'ceturtdiena', 'piektdiena', 'sestdiena', 'svētdiena'];
  let currentDay = null;
  let currentDayKey = null;
  
  const grouped = {};
  
  rows.forEach((row, idx) => {
    const firstCellText = (row[0]?.text || '').trim().toLowerCase();
    
    // Check if this row starts with a day name
    const foundDay = dayNames.find(day => firstCellText.includes(day));
    
    if (foundDay) {
      const originalDayText = (row[0]?.text || '').trim();
      currentDay = originalDayText;
      
      // Use date if available in mapping, otherwise use day name
      currentDayKey = dateMapping[originalDayText] || originalDayText;
      
      if (!grouped[currentDayKey]) {
        grouped[currentDayKey] = [];
      }
      console.log(`Found day: ${currentDay}, using key: ${currentDayKey}`);
      
      // If the day row has other data, include it
      const restOfRow = row.slice(1);
      if (restOfRow.some(cell => cell?.text)) {
        grouped[currentDayKey].push(row);
      }
    } else if (currentDayKey && row.some(cell => cell?.text)) {
      // Add non-empty rows to the current day
      grouped[currentDayKey].push(row);
    }
  });
  
  console.log('Grouped by day:', grouped);
  return grouped;
}

function groupByTime(dayGrouped) {
  // For each day, group activities by time and exclude day/time columns
  // Build arrays with [activityName, groupInfo, location]
  const result = {};
  
  for (const [day, activities] of Object.entries(dayGrouped)) {
    result[day] = {};
    
    activities.forEach((row) => {
      const timeCell = row[1] || {};
      const time = (timeCell.text || '').trim();
      
      if (time) {
        if (!result[day][time]) {
          result[day][time] = [];
        }
        
        // Build activity array: [activityName, groupInfo, location]
        // Columns after day and time (slice from index 2)
        const activityCells = row.slice(2);
        
        if (activityCells.length > 0) {
          const activityArray = [];
          
          // First cell is activity name with location
          const firstCell = activityCells[0] || {};
          const activityName = (firstCell.text || '').trim();
          const location = (firstCell.location || '').trim();
          
          if (activityName) {
            activityArray.push(activityName);
          }
          
          // Second cell is group info
          if (activityCells.length > 1) {
            const groupCell = activityCells[1] || {};
            const groupInfo = (groupCell.text || '').trim();
            if (groupInfo) {
              activityArray.push(groupInfo);
            }
          }
          
          // Add location as third element if it exists
          if (location) {
            activityArray.push(location);
          }
          
          // Only add if array has content
          if (activityArray.length > 0) {
            result[day][time].push(activityArray);
          }
        }
      }
    });
    
    // Remove time slots where no activities were added
    for (const [time, activities] of Object.entries(result[day])) {
      if (activities.length === 0) {
        delete result[day][time];
        console.log(`Removed empty time slot: ${day} - ${time}`);
      }
    }
  }
  
  console.log('Grouped by day and time:', result);
  return result;
}

function mergeActivityTypes(groupedByTime) {
  // Merge activity types with following activities within each time slot
  const result = {};
  
  for (const [day, timeSlots] of Object.entries(groupedByTime)) {
    result[day] = {};
    
    for (const [time, activities] of Object.entries(timeSlots)) {
      // Filter out standalone activity type rows (e.g., "Prakse" with empty second cell and no following activities)
      // Exception: Keep "Teorija" rows even if standalone
      const filtered = activities.filter((activity, idx) => {
        const firstCell = activity[0] || '';
        const secondCell = activity[1] || '';
        
        // Check if this is an activity type row (one word, no spaces, second cell empty)
        const isActivityType = firstCell && !firstCell.includes(' ') && !secondCell.trim();
        
        if (isActivityType) {
            // TODO: Remove this if its unnecessary
          // Always keep "Teorija"
          if (firstCell.toLowerCase() === 'teorija') {
            console.log(`Keeping "Teorija" in ${day} ${time}`);
            return true;
          }
          
          // Check if there are any non-empty activities after this one
          const hasFollowingActivities = activities.slice(idx + 1).some(act => 
            act.some(cell => cell && cell.trim())
          );
          
          if (!hasFollowingActivities) {
            console.log(`Removing standalone activity type "${firstCell}" in ${day} ${time}`);
            return false; // Remove this row
          }
        }
        
        return true; // Keep this row
      });
      
      // Skip if no activities remain after filtering
      if (filtered.length === 0) {
        continue;
      }
      
      // Check if first activity is an activity type that needs merging
      if (filtered.length > 1) {
        const firstActivity = filtered[0];
        const firstCell = firstActivity[0] || '';
        const secondCell = firstActivity[1] || '';
        
        const isActivityType = firstCell && !firstCell.includes(' ') && !secondCell.trim();
        
        if (isActivityType) {
          const activityType = firstCell;
          console.log(`Found activity type in ${day} ${time}: ${activityType}`);
          
          // Merge: prepend activity type to following activities
          const merged = filtered.slice(1)
            .filter(activity => activity.some(cell => cell && cell.trim()))
            .map(activity => {
              const mergedActivity = [...activity];
              if (mergedActivity[0]) {
                mergedActivity[0] = `${activityType}: ${mergedActivity[0]}`;
              }
              return mergedActivity;
            });
          
          result[day][time] = merged;
          console.log(`Merged activities in ${day} ${time}:`, merged);
          continue;
        }
      }
      
      // No activity type or single activity, keep as is
      result[day][time] = filtered;
    }
  }
  
  console.log('After merging activity types:', result);
  return result;
}

function filterByGroup(mergedData, selectedGroup) {
  // Filter activities by group (I gr., II gr., III gr.)
  // Handles typos like "Igr" or "I gr" without period
  const result = {};
  
  console.log(`Filtering by group: ${selectedGroup}`);
  
  // Helper function to check if text contains a specific group
  function containsGroup(text, groupNum) {
    const normalized = text.toLowerCase().replace(/\s+/g, ' ');
    
    if (groupNum === '1') {
      // Match: "i gr.", "i gr", "igr.", "igr"
      return /\bi\s*gr\.?/i.test(normalized);
    } else if (groupNum === '2') {
      // Match: "ii gr.", "ii gr", "iigr.", "iigr"
      return /\bii\s*gr\.?/i.test(normalized);
    } else if (groupNum === '3') {
      // Match: "iii gr.", "iii gr", "iiigr.", "iiigr"
      return /\biii\s*gr\.?/i.test(normalized);
    }
    return false;
  }
  
  for (const [day, timeSlots] of Object.entries(mergedData)) {
    result[day] = {};
    
    for (const [time, activities] of Object.entries(timeSlots)) {
      const filtered = activities.filter(activity => {
        // Join all cells to check entire activity text
        const activityText = activity.join(' ');
        
        // Check if activity mentions any group
        const hasGroup1 = containsGroup(activityText, '1');
        const hasGroup2 = containsGroup(activityText, '2');
        const hasGroup3 = containsGroup(activityText, '3');
        const hasAnyGroup = hasGroup1 || hasGroup2 || hasGroup3;
        
        // If no group mentioned, include it (applies to all groups)
        if (!hasAnyGroup) {
          console.log(`Including (no group specified):`, activity);
          return true;
        }
        
        // If group mentioned, ONLY include if it matches selected group
        const matchesSelectedGroup = containsGroup(activityText, selectedGroup);
        
        if (matchesSelectedGroup) {
          console.log(`Including (matches group ${selectedGroup}):`, activity);
        } else {
          console.log(`Excluding (has different group, not ${selectedGroup}):`, activity);
        }
        
        return matchesSelectedGroup;
      });
      
      // Only include time slot if it has activities after filtering
      if (filtered.length > 0) {
        result[day][time] = filtered;
      }
    }
    
    // Remove day if no time slots remain
    if (Object.keys(result[day]).length === 0) {
      delete result[day];
    }
  }
  
  console.log('After filtering by group:', result);
  return result;
}

function generateICS(filteredData) {
  // Generate ICS calendar file from filtered timetable data
  const events = [];
  
  console.log('=== Generating ICS from filtered data ===');
  console.log('Days in filtered data:', Object.keys(filteredData));
  
  for (const [dateStr, timeSlots] of Object.entries(filteredData)) {
    console.log(`\nProcessing day: ${dateStr}`);
    console.log(`  Time slots:`, Object.keys(timeSlots));
    
    // Parse the date (format: DD.MM.YYYY)
    const dateMatch = dateStr.match(/(\d{2})\.(\d{2})\.(\d{4})/);
    if (!dateMatch) {
      console.warn(`  ⚠️ Skipping invalid date format: ${dateStr}`);
      continue;
    }
    
    const day = parseInt(dateMatch[1]);
    const month = parseInt(dateMatch[2]) - 1; // JS months are 0-indexed
    const year = parseInt(dateMatch[3]);
    console.log(`  ✓ Parsed date: ${year}-${month+1}-${day}`);
    
    for (const [timeStr, activities] of Object.entries(timeSlots)) {
      console.log(`    Time: ${timeStr}, Activities: ${activities.length}`);
      
      // Parse time (format: HH:MM-HH:MM, HH.MM - HH.MM, or HH:MM)
      // Handle both : and . as separators, with optional spaces around dash
      const timeMatch = timeStr.match(/(\d{1,2})[:.](\d{2})\s*-\s*(\d{1,2})[:.](\d{2})/);
      if (!timeMatch) {
        console.warn(`    ⚠️ Skipping invalid time format: ${timeStr}`);
        continue;
      }
      
      const startHour = parseInt(timeMatch[1]);
      const startMinute = parseInt(timeMatch[2]);
      const endHour = parseInt(timeMatch[3]);
      const endMinute = parseInt(timeMatch[4]);
      
      // Create date objects
      const startDate = new Date(year, month, day, startHour, startMinute);
      const endDate = new Date(year, month, day, endHour, endMinute);
      
      // Process each activity
      activities.forEach((activity, idx) => {
        const activityName = activity[0] || 'Activity';
        const groupInfo = activity[1] || '';
        const location = activity[2] || '';
        
        console.log(`      [${idx}] ${activityName} | ${groupInfo} | ${location}`);
        
        const summary = activityName;
        const description = groupInfo ? `Pasniedzējs: ${groupInfo}` : '';
        
        events.push({
          summary,
          description,
          location,
          startDate,
          endDate
        });
      });
    }
  }
  
  console.log(`\n✓ Generated ${events.length} events total`);
  
  // Format dates for ICS (YYYYMMDDTHHmmss)
  function formatICSDate(date) {
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    const hours = String(date.getHours()).padStart(2, '0');
    const minutes = String(date.getMinutes()).padStart(2, '0');
    const seconds = String(date.getSeconds()).padStart(2, '0');
    return `${year}${month}${day}T${hours}${minutes}${seconds}`;
  }
  
  // Generate ICS content
  let icsContent = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Grafiks Timetable//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH'
  ];
  
  events.forEach((event, index) => {
    const uid = `event-${Date.now()}-${index}@grafiks`;
    const dtstamp = formatICSDate(new Date());
    const dtstart = formatICSDate(event.startDate);
    const dtend = formatICSDate(event.endDate);
    
    icsContent.push('BEGIN:VEVENT');
    icsContent.push(`UID:${uid}`);
    icsContent.push(`DTSTAMP:${dtstamp}`);
    icsContent.push(`DTSTART:${dtstart}`);
    icsContent.push(`DTEND:${dtend}`);
    icsContent.push(`SUMMARY:${event.summary}`);
    
    if (event.description) {
      icsContent.push(`DESCRIPTION:${event.description}`);
    }
    
    if (event.location) {
      icsContent.push(`LOCATION:${event.location}`);
    }
    
    icsContent.push('END:VEVENT');
  });
  
  icsContent.push('END:VCALENDAR');
  
  return icsContent.join('\r\n');
}

function downloadICS(icsContent, filename = 'timetable.ics') {
  const blob = new Blob([icsContent], { type: 'text/calendar;charset=utf-8' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(link.href);
}

fileInput.addEventListener('change', async (e) => {
  const file = e.target.files && e.target.files[0];
  if (!file) {
    setStatus('No file selected');
    return;
  }
  if (!/\.xlsx$/i.test(file.name)) {
    setStatus('Unsupported file type. Please choose a .xlsx file.', true);
    return;
  }
  setStatus(`Reading ${file.name} ...`);

  try {
    console.log('Starting file read...');
    const arrayBuffer = await file.arrayBuffer();
    console.log('ArrayBuffer loaded, size:', arrayBuffer.byteLength);
    
    const { rows, mergedCells } = await parseXLSX(arrayBuffer);
    console.log('Parsing complete. Rows:', rows.length, 'Merged cells:', mergedCells.length);
    
    setStatus(`Loaded ${file.name}. Rows: ${rows.length}`);

    // Extract date mapping from row 4
    const dateMapping = extractDateMapping(rows);
    
    // Group rows by day (using dates if available)
    const groupedByDay = groupRowsByDay(rows, dateMapping);
    
    // Further group by time within each day (builds arrays with location)
    const groupedByDayAndTime = groupByTime(groupedByDay);
    
    // Merge activity types with activities
    const mergedData = mergeActivityTypes(groupedByDayAndTime);
    
    // Get selected group and filter
    const groupSelect = document.getElementById('group');
    const selectedGroup = groupSelect.value;
    const filteredData = filterByGroup(mergedData, selectedGroup);

    // Render grouped preview
    const MAX_ROWS = 200;
    let text = '';
    let rowCount = 0;
    
    for (const [day, timeGroups] of Object.entries(filteredData)) {
      if (rowCount >= MAX_ROWS) break;
      
      text += `\n=== ${day} ===\n`;
      rowCount++;
      
      for (const [time, activities] of Object.entries(timeGroups)) {
        if (rowCount >= MAX_ROWS) break;
        
        text += `  ${time}\n`;
        rowCount++;
        
        activities.forEach((activityData) => {
          if (rowCount >= MAX_ROWS) return;
          // activityData already has day and time removed
          text += `    ${activityData.map(cell => String(cell || '').replace(/\n/g, ' ')).join('\t')}\n`;
          rowCount++;
        });
      }
    }
    
    outputEl.textContent = text || `No activities found for Group ${selectedGroup}`;

    // Show download button
    const downloadBtn = document.getElementById('downloadIcs');
    downloadBtn.style.display = 'inline-block';

    // Auto-download ICS file
    const icsContent = generateICS(filteredData);
    downloadICS(icsContent, `timetable-group${selectedGroup}.ics`);
    setStatus(`Loaded ${file.name} and downloaded calendar for Group ${selectedGroup}!`);

    // Expose globally for console exploration
    window.__xlsxRows = rows;
    window.__xlsxGroupedByDay = groupedByDay;
    window.__xlsxGroupedByTime = groupedByDayAndTime;
    window.__xlsxMerged = mergedData;
    window.__xlsxFiltered = filteredData;
    window.__xlsxMergedCells = mergedCells;
    console.info('Parsed rows:', rows.slice(0, 10));
    console.info('Grouped by day:', groupedByDay);
    console.info('Grouped by day and time:', groupedByDayAndTime);
    console.info('Filtered by group:', filteredData);
  } catch (err) {
    console.error(err);
    setStatus('Failed to read workbook: ' + err.message, true);
  }
});

// Group selector change - re-filter data
const groupSelect = document.getElementById('group');
groupSelect.addEventListener('change', () => {
  if (window.__xlsxMerged) {
    const selectedGroup = groupSelect.value;
    const filteredData = filterByGroup(window.__xlsxMerged, selectedGroup);
    window.__xlsxFiltered = filteredData;
    
    // Re-render output
    const MAX_ROWS = 200;
    let text = '';
    let rowCount = 0;
    
    for (const [day, timeGroups] of Object.entries(filteredData)) {
      if (rowCount >= MAX_ROWS) break;
      
      text += `\n=== ${day} ===\n`;
      rowCount++;
      
      for (const [time, activities] of Object.entries(timeGroups)) {
        if (rowCount >= MAX_ROWS) break;
        
        text += `  ${time}\n`;
        rowCount++;
        
        activities.forEach((activityData) => {
          if (rowCount >= MAX_ROWS) return;
          text += `    ${activityData.map(cell => String(cell || '').replace(/\n/g, ' ')).join('\t')}\n`;
          rowCount++;
        });
      }
    }
    
    outputEl.textContent = text || `No activities found for Group ${selectedGroup}`;
    setStatus(`Showing activities for Group ${selectedGroup}`);
  }
});

// Download ICS button
const downloadBtn = document.getElementById('downloadIcs');
downloadBtn.addEventListener('click', () => {
  if (window.__xlsxFiltered) {
    const groupSelect = document.getElementById('group');
    const selectedGroup = groupSelect.value;
    
    console.log('=== DEBUG: Filtered data for ICS export ===');
    console.log('Keys (days):', Object.keys(window.__xlsxFiltered));
    console.log('Full filtered data:', window.__xlsxFiltered);
    
    const icsContent = generateICS(window.__xlsxFiltered);
    downloadICS(icsContent, `timetable-group${selectedGroup}.ics`);
    
    setStatus(`Downloaded calendar for Group ${selectedGroup}!`);
  } else {
    setStatus('No data to export. Please upload a file first.', true);
  }
});

// Drag & drop support
document.addEventListener('dragover', (e) => e.preventDefault());
document.addEventListener('drop', (e) => {
  e.preventDefault();
  if (e.dataTransfer.files && e.dataTransfer.files[0]) {
    fileInput.files = e.dataTransfer.files;
    fileInput.dispatchEvent(new Event('change'));
  }
});
