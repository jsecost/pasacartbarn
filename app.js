const dropZone = document.getElementById("dropZone");
const fileInput = document.getElementById("fileInput");
const outputContainer = document.getElementById("outputTableContainer");
const outputBody = document.getElementById("outputTableBody");
const downloadBtn = document.getElementById("downloadBtn");
const printBtn = document.getElementById("printBtn");
const searchInput = document.getElementById("searchInput");
const searchResults = document.getElementById("searchResults");

// Pushcart data loaded from CSV
let pushcartData = [];

// Load pushcart database from CSV
async function loadPushcartData() {
  try {
    const response = await fetch('pushcarts.csv');
    const csvText = await response.text();
    const lines = csvText.split(/\r?\n/).filter(line => line.trim());

    // Skip header row
    for (let i = 1; i < lines.length; i++) {
      const parts = lines[i].split(',');
      if (parts.length >= 4) {
        pushcartData.push({
          name: parts[0].trim().toLowerCase(),
          alt: parts[1].trim().toLowerCase(),
          location: parts[2].trim(),
          type: parts[3].trim()
        });
      }
    }
    console.log(`Loaded ${pushcartData.length} pushcart entries`);
  } catch (error) {
    console.error('Error loading pushcart data:', error);
    alert('Failed to load pushcart database. Please refresh the page.');
  }
}

// Load data on page load
loadPushcartData();

// === SEARCH FUNCTION ===
searchInput.addEventListener("input", (e) => {
  const query = e.target.value.toLowerCase().trim();
  searchResults.innerHTML = "";

  if (!query) return;

  const matches = pushcartData.filter(
    (entry) =>
      entry.name.toLowerCase().includes(query) ||
      (entry.alt && entry.alt.toLowerCase().includes(query))
  );

  if (matches.length === 0) {
    searchResults.innerHTML = "<li>No matches found.</li>";
    return;
  }

  matches.forEach((m) => {
    const li = document.createElement("li");
    li.textContent = `${capitalize(m.name)} — ${m.location} (${m.type})`;
    searchResults.appendChild(li);
  });
});

function capitalize(str) {
  return str.charAt(0).toUpperCase() + str.slice(1);
}

// === DRAG & DROP ===
dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("dragover");
});

dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("dragover");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("dragover");
  handleFile(e.dataTransfer.files[0]);
});

fileInput.addEventListener("change", (e) => handleFile(e.target.files[0]));

function handleFile(file) {
  if (!file) return;
  const name = file.name.toLowerCase();
  if (name.endsWith(".pdf")) handlePdf(file);
  else if (name.endsWith(".csv")) handleCsv(file);
  else if (name.endsWith(".xlsx")) handleXlsx(file);
  else alert("Unsupported file type.");
}

// === CSV ===
function handleCsv(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const rows = e.target.result.split(/\r?\n/).map((r) => r.split(","));
    parseAndMatch(rows);
  };
  reader.readAsText(file);
}

// === XLSX ===
function handleXlsx(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    parseAndMatch(rows);
  };
  reader.readAsArrayBuffer(file);
}

// === PDF ===
async function handlePdf(file) {
  outputBody.innerHTML = `<tr><td colspan="4">Processing PDF...</td></tr>`;
  outputContainer.classList.remove("hidden");

  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  let allText = '';

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    content.items.forEach((item) => {
      allText += item.str + ' ';
    });
  }

  // Parse PDF text into rows
  const lines = allText.split(/\n/).filter(line => line.trim());
  const rows = lines.map((line) => line.trim().split(/\s+/));
  parseAndMatch(rows);
}

// === PARSE AND MATCH ===
function parseAndMatch(rows) {
  const matches = [];
  const timeRegex = /^(\d{1,2}):?(\d{2})\s*(am|pm)?$/i;

  rows.forEach((row) => {
    // Combine row into single text for easier parsing
    const rowText = Array.isArray(row) ? row.join(' ') : String(row);
    const words = rowText.toLowerCase().split(/\s+/);

    // Look for time in the row
    let teeTime = '';
    for (let i = 0; i < words.length; i++) {
      const word = words[i];
      // Check if word looks like a time (e.g., "7:30", "730", "10:15am")
      if (timeRegex.test(word)) {
        teeTime = word;
        break;
      }
      // Check if time is split (e.g., "7:30" "am")
      if (i < words.length - 1 && /^\d{1,2}:\d{2}$/.test(word) && /^(am|pm)$/i.test(words[i+1])) {
        teeTime = word + words[i+1];
        break;
      }
    }

    // Look for names in the row
    const rowLower = rowText.toLowerCase();
    pushcartData.forEach((entry) => {
      // Check primary name
      if (entry.name && rowLower.includes(entry.name)) {
        matches.push({
          time: teeTime || 'N/A',
          name: capitalize(entry.name),
          location: entry.location,
          type: entry.type
        });
      }
      // Check alternate name
      else if (entry.alt && rowLower.includes(entry.alt)) {
        matches.push({
          time: teeTime || 'N/A',
          name: capitalize(entry.name),
          location: entry.location,
          type: entry.type
        });
      }
    });
  });

  // Remove duplicates
  const uniqueMatches = [];
  const seen = new Set();
  matches.forEach(match => {
    const key = `${match.time}-${match.name}`;
    if (!seen.has(key)) {
      seen.add(key);
      uniqueMatches.push(match);
    }
  });

  // Sort by time
  uniqueMatches.sort((a, b) => {
    if (a.time === 'N/A') return 1;
    if (b.time === 'N/A') return -1;
    return parseTime(a.time) - parseTime(b.time);
  });

  displayMatches(uniqueMatches);
}

// Helper to parse time for sorting
function parseTime(timeStr) {
  const match = timeStr.match(/(\d{1,2}):?(\d{2})\s*(am|pm)?/i);
  if (!match) return 0;

  let hours = parseInt(match[1]);
  const minutes = parseInt(match[2]);
  const meridiem = match[3] ? match[3].toLowerCase() : '';

  if (meridiem === 'pm' && hours !== 12) hours += 12;
  if (meridiem === 'am' && hours === 12) hours = 0;

  return hours * 60 + minutes;
}

// === DISPLAY MATCHES ===
function displayMatches(matches) {
  outputContainer.classList.remove("hidden");
  outputBody.innerHTML = "";

  if (matches.length === 0) {
    outputBody.innerHTML = '<tr><td colspan="4">NO MATCHES FOUND IN THE UPLOADED FILE.</td></tr>';
    return;
  }

  matches.forEach((match) => {
    const tr = document.createElement("tr");

    ['time', 'name', 'location', 'type'].forEach((key) => {
      const td = document.createElement("td");
      td.textContent = match[key].toUpperCase();
      tr.appendChild(td);
    });

    outputBody.appendChild(tr);
  });
}

// === PRINT ===
printBtn.addEventListener("click", () => {
  window.print();
});

// === DOWNLOAD CSV ===
downloadBtn.addEventListener("click", () => {
  let csv = "Time,Name,Location,Type\n";
  const rows = outputBody.querySelectorAll("tr");
  rows.forEach((tr) => {
    const cells = Array.from(tr.children).map((td) => td.textContent);
    csv += cells.join(",") + "\n";
  });
  const blob = new Blob([csv], { type: "text/csv" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "pullsheet.csv";
  link.click();
});

// === FADE-IN ANIMATION DELAY ===
window.addEventListener("load", () => {
  document.querySelectorAll(".fade-in").forEach((el, i) => {
    el.style.animationDelay = `${i * 0.2}s`;
  });
});
