// ========= DOM ELEMENTS =========
const hostelsWrap = document.getElementById('hostelsWrap');
const hostelCountInput = document.getElementById('hostelCount');
const genHostelsBtn = document.getElementById('genHostelsBtn');
const allocateBtn = document.getElementById('allocateBtn');
const clearBtn = document.getElementById('clearBtn');
const statusEl = document.getElementById('status');
const studentFileInput = document.getElementById('studentFile'); // Excel upload input

let studentsData = []; // will hold {rollNo, name, year}

// Escape HTML
function escapeHtml(str) {
  return (str + "").replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

// ========= FILE UPLOAD =========
studentFileInput.addEventListener('change', handleFile, false);

function handleFile(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();

  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(sheet);

    // Flexible column matching - case insensitive
    studentsData = json.map(row => {
      const yearKey = Object.keys(row).find(k =>
        ['year', 'yr', 'year of study', 'yearofstudy', 'study year'].includes(k.toLowerCase().trim())
      );
      const rollKey = Object.keys(row).find(k =>
        ['roll no', 'rollno', 'roll number', 'rollnumber', 'roll'].includes(k.toLowerCase().trim())
      );
      const nameKey = Object.keys(row).find(k =>
        ['student name', 'studentname', 'name', 'student'].includes(k.toLowerCase().trim())
      );
      return {
        rollNo: rollKey ? String(row[rollKey]) : "",
        name: nameKey ? String(row[nameKey]) : "",
        year: yearKey ? String(row[yearKey]).trim() : ""
      };
    });

    const yearSample = studentsData.slice(0, 3).map(s => s.name + " -> year=\"" + s.year + "\"").join("\n");
    alert("Loaded " + studentsData.length + " students!\n\nYear sample:\n" + yearSample + "\n\n(If year is blank, rename the column to: Year)");
  };

  reader.readAsArrayBuffer(file);
}

// ========= HOSTEL + ROOM UI =========
function makeRoomTypeRow(htIndex, rtIndex) {
  const row = document.createElement('div');
  row.className = 'room-type-row';
  row.innerHTML = `
    <div>${rtIndex + 1}</div>
    <input type="number" min="0" placeholder="No. of rooms" />
    <input type="number" min="0" placeholder="Persons/room" />
    <input type="text" placeholder="Total" disabled />
  `;

  const [label, roomsInput, pprInput, totalInput] = row.querySelectorAll('div,input');

  function updateTotal() {
    const rooms = parseInt(roomsInput.value || '0', 10);
    const ppr = parseInt(pprInput.value || '0', 10);
    const total = rooms > 0 && ppr > 0 ? rooms * ppr : 0;
    totalInput.value = total > 0 ? total : '';
    updateGrandTotal();
  }

  roomsInput.addEventListener('input', updateTotal);
  pprInput.addEventListener('input', updateTotal);

  return row;
}

function makeHostelRow(index, data = { name: '', types: 0 }) {
  const row = document.createElement('div');
  row.className = 'row card hostel-block';
  row.style.padding = '12px';
  row.style.border = '1px solid #ddd';
  row.style.marginBottom = '12px';

  row.innerHTML = `
    <div style="display:flex; gap:12px; align-items:end; margin-bottom:10px;">
      <div>
        <label>Hostel ${index + 1} Name</label>
        <input type="text" placeholder="e.g., Vaigai" value="${data.name}" />
      </div>
      <div>
        <label>No. of Room Types</label>
        <input type="number" min="0" placeholder="e.g., 3" value="${data.types}" />
      </div>
      <button class="genTypesBtn">Generate Types</button>
      <button class="remove" title="Remove hostel">×</button>
    </div>
    <div class="room-types"></div>
  `;

  const [nameInput, typesInput] = row.querySelectorAll('input');
  const genTypesBtn = row.querySelector('.genTypesBtn');
  const roomTypesContainer = row.querySelector('.room-types');

  genTypesBtn.addEventListener('click', () => {
    roomTypesContainer.innerHTML = '';
    const header = document.createElement('div');
    header.className = 'room-type-header';
    header.innerHTML = `<div></div><div>No. of Rooms</div><div>Persons/Room</div><div>Total</div>`;
    roomTypesContainer.appendChild(header);

    const count = parseInt(typesInput.value || '0', 10);
    for (let i = 0; i < count; i++) {
      roomTypesContainer.appendChild(makeRoomTypeRow(index, i));
    }
    updateGrandTotal();
  });

  row.querySelector('.remove').addEventListener('click', () => {
    row.remove();
    renumberHostels();
    updateGrandTotal();
  });

  return row;
}

function renumberHostels() {
  [...hostelsWrap.querySelectorAll('.row.card')].forEach((row, i) => {
    const label = row.querySelector('label');
    if (label) label.innerText = `Hostel ${i + 1} Name`;
  });
}

function updateGrandTotal() {
  let grandTotal = 0;
  [...hostelsWrap.querySelectorAll('.row.card')].forEach(hostelRow => {
    const roomTypeRows = hostelRow.querySelectorAll('.room-type-row');
    roomTypeRows.forEach(rtRow => {
      const inputs = rtRow.querySelectorAll('input');
      const rooms = parseInt(inputs[0].value || '0', 10);
      const ppr = parseInt(inputs[1].value || '0', 10);
      const totalInput = inputs[2];
      const total = rooms > 0 && ppr > 0 ? rooms * ppr : 0;
      totalInput.value = total > 0 ? total : '';
      grandTotal += total;
    });
  });

  let oldBox = document.getElementById('grandTotalBox');
  if (oldBox) oldBox.remove();

  const row = document.createElement('div');
  row.id = 'grandTotalBox';
  row.innerHTML = `<strong>Grand Total Capacity: ${grandTotal}</strong>`;
  hostelsWrap.appendChild(row);
}

function generateHostelFields() {
  const count = Math.max(0, parseInt(hostelCountInput.value || '0', 10));
  const current = hostelsWrap.querySelectorAll('.row.card').length;

  if (count > current) {
    for (let i = current; i < count; i++) hostelsWrap.appendChild(makeHostelRow(i));
  } else if (count < current) {
    for (let i = current - 1; i >= count; i--) hostelsWrap.querySelectorAll('.row.card')[i].remove();
  }
  renumberHostels();
  updateGrandTotal();
}

genHostelsBtn.addEventListener('click', generateHostelFields);
generateHostelFields(); // init

clearBtn.addEventListener('click', () => {
  statusEl.innerHTML = '';
  document.getElementById('resultsTbody').innerHTML = '';
  // Also clear the unallocated section
  const unallocSection = document.getElementById('unallocatedSection');
  if (unallocSection) unallocSection.innerHTML = '';
});

// ========= ALLOCATION =========
allocateBtn.addEventListener('click', () => {
  statusEl.innerHTML = '';

  if (studentsData.length === 0) {
    alert("⚠️ Please upload a student Excel file first!");
    return;
  }

  // ---- Build hostel room slots ----
  const hostels = [];
  [...hostelsWrap.querySelectorAll('.row.card')].forEach((hostelRow, hIndex) => {
    const nameInput = hostelRow.querySelector('input[type="text"]');
    const hostelName = (nameInput.value || '').trim() || `Hostel ${hIndex + 1}`;

    const roomTypeRows = hostelRow.querySelectorAll('.room-type-row');
    roomTypeRows.forEach((rtRow, rtIndex) => {
      const inputs = rtRow.querySelectorAll('input');
      const rooms = parseInt(inputs[0].value || '0', 10);
      const ppr = parseInt(inputs[1].value || '0', 10);
      if (rooms > 0 && ppr > 0) {
        hostels.push({ hostel: hostelName, type: `${rtIndex + 1}`, rooms, ppr });
      }
    });
  });

  const capacity = hostels.reduce((sum, h) => sum + h.rooms * h.ppr, 0);

  // ---- Group & shuffle students by year ----
  const groups = {};
  studentsData.forEach(s => {
    const yr = String(s.year);
    if (!groups[yr]) groups[yr] = [];
    groups[yr].push(s);
  });

  // Shuffle within each year
  Object.keys(groups).forEach(y => {
    groups[y] = groups[y].sort(() => Math.random() - 0.5);
  });

  // ---- Allocate: SAME YEAR per room ----
  // Strategy: iterate over each room slot; pick a year that still has students;
  // fill the room completely with that year's students (or as many as remain for that year).
  // Never mix years in the same room.

  let rows = [];
  let yearKeys = Object.keys(groups);
  let yearIndex = 0; // round-robin through years for variety

  for (const h of hostels) {
    for (let room = 1; room <= h.rooms; room++) {
      if (yearKeys.length === 0) break;

      // Pick the current year (round-robin)
      yearIndex = yearIndex % yearKeys.length;
      const currentYear = yearKeys[yearIndex];
      const yearStudents = groups[currentYear];

      // Fill this room with ONLY students from currentYear
      for (let seat = 1; seat <= h.ppr; seat++) {
        if (yearStudents.length === 0) break; // room may have empty cots if year exhausted
        const student = yearStudents.shift();
        rows.push({
          hostel: h.hostel,
          rollNo: student.rollNo,
          name: student.name,
          type: h.type,
          roomNumber: room,
          cotNo: seat,
          year: student.year
        });
      }

      // If year is exhausted, remove it and don't advance yearIndex (next year takes this index)
      if (groups[currentYear].length === 0) {
        delete groups[currentYear];
        yearKeys = Object.keys(groups);
        // Don't increment yearIndex — the deleted slot shifts everything
      } else {
        yearIndex++; // move to next year for next room
      }
    }
    if (yearKeys.length === 0) break;
  }

  // ---- Collect unallocated students ----
  // Any students remaining in groups were not placed
  const unallocated = [];
  Object.values(groups).forEach(arr => arr.forEach(s => unallocated.push(s)));

  // ---- Status message ----
  let msg = '';
  if (studentsData.length === 0) {
    msg = '<div>No students to allocate.</div>';
  } else if (unallocated.length > 0) {
    msg = `<div>⚠️ <b>${unallocated.length}</b> student(s) could not be allocated. Capacity = ${capacity}, Students = ${studentsData.length}</div>`;
  } else {
    msg = `<div>✅ All ${studentsData.length} students allocated. Capacity = ${capacity}</div>`;
  }
  statusEl.innerHTML = msg;

  // ---- Render allocated table ----
  let tbody = document.getElementById('resultsTbody');
  tbody.innerHTML = '';

  let colorToggle = true;
  let lastRoomKey = null;
  rows.forEach(r => {
    const tr = document.createElement('tr');
    const roomKey = `${r.hostel}-${r.type}-${r.roomNumber}`;

    if (roomKey !== lastRoomKey) {
      colorToggle = !colorToggle;
      lastRoomKey = roomKey;
    }

    const baseClass = colorToggle ? 'room-color-1' : 'room-color-2';
    tr.className = `${baseClass} year-${r.year}`;

    tr.innerHTML = `
      <td>${escapeHtml(r.hostel)}</td>
      <td>${escapeHtml(r.rollNo)}</td>
      <td>${escapeHtml(r.name)}</td>
      <td>${escapeHtml(r.type)}</td>
      <td>${r.roomNumber}</td>
      <td>${r.cotNo}</td>
      <td><span class="year-badge badge-yr-${escapeHtml(r.year)}">Year ${escapeHtml(r.year)}</span></td>
    `;

    tbody.appendChild(tr);
  });

  // ---- Render unallocated section ----
  const unallocSection = document.getElementById('unallocatedSection');
  if (unallocated.length > 0) {
    let html = `
      <div class="unalloc-header">
        <span class="unalloc-icon">⚠️</span>
        <span>Unallocated Students <span class="unalloc-count">${unallocated.length}</span></span>
      </div>
      <p class="unalloc-reason">These students could not be assigned a room due to insufficient hostel capacity.</p>
      <table class="unalloc-table">
        <thead>
          <tr>
            <th>#</th>
            <th>Roll No</th>
            <th>Student Name</th>
            <th>Year</th>
          </tr>
        </thead>
        <tbody>
          ${unallocated.map((s, i) => `
            <tr class="year-${escapeHtml(String(s.year))}">
              <td>${i + 1}</td>
              <td>${escapeHtml(s.rollNo)}</td>
              <td>${escapeHtml(s.name)}</td>
              <td><span class="year-badge badge-yr-${escapeHtml(String(s.year))}">Year ${escapeHtml(String(s.year))}</span></td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
    unallocSection.innerHTML = html;
    unallocSection.style.display = 'block';
  } else {
    unallocSection.innerHTML = '';
    unallocSection.style.display = 'none';
  }
});