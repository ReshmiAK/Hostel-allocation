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

const fileMsgEl = document.getElementById('fileMsg');
const validationBox = document.getElementById('validationBox');
const printBtn = document.getElementById('printBtn');
const excelBtn = document.getElementById('excelBtn');
const fillGapsInput = document.getElementById('fillGaps');

let lastResult = null; // last allocation, used by Print / Excel export

// ========= SMALL HELPERS =========
function setMsg(el, html, kind) {
  el.innerHTML = html;
  el.className = html ? `msg msg-${kind}` : 'msg';
  el.style.display = html ? 'block' : 'none';
}

function issueList(items, max = 15) {
  const shown = items.slice(0, max).map(i => `<li>${escapeHtml(i)}</li>`).join('');
  const more = items.length > max ? `<li>…and ${items.length - max} more</li>` : '';
  return `<ul>${shown}${more}</ul>`;
}

// Safe CSS class fragment for a year value
function yrClass(year) {
  return String(year).replace(/[^\w-]/g, '_');
}

function norm(s) {
  return String(s).toLowerCase().replace(/\s+/g, ' ').trim();
}

// ========= FILE UPLOAD =========
studentFileInput.addEventListener('change', handleFile, false);

const COLUMN_ALIASES = {
  rollNo: ['roll no', 'rollno', 'roll number', 'rollnumber', 'roll'],
  name: ['student name', 'studentname', 'name', 'student'],
  year: ['year', 'yr', 'year of study', 'yearofstudy', 'study year']
};

function findColumn(keys, aliases) {
  return keys.find(k => aliases.includes(norm(k)));
}

function handleFile(event) {
  const file = event.target.files[0];
  studentsData = [];
  resetResults();
  setMsg(fileMsgEl, '', '');
  if (!file) return;

  if (typeof XLSX === 'undefined') {
    setMsg(fileMsgEl, 'The Excel reader library could not be loaded. Check your internet connection and reload the page.', 'error');
    return;
  }

  const reader = new FileReader();
  reader.onerror = () => setMsg(fileMsgEl, 'Could not read the file. Please try again.', 'error');

  reader.onload = function (e) {
    let json;
    try {
      const workbook = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      json = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    } catch (err) {
      setMsg(fileMsgEl, 'This file could not be read. Make sure it is a valid .xlsx workbook.', 'error');
      return;
    }

    if (json.length === 0) {
      setMsg(fileMsgEl, 'The first sheet has no student rows. The first row must be a header row.', 'error');
      return;
    }

    const keys = Object.keys(json[0]);
    const rollKey = findColumn(keys, COLUMN_ALIASES.rollNo);
    const nameKey = findColumn(keys, COLUMN_ALIASES.name);
    const yearKey = findColumn(keys, COLUMN_ALIASES.year);

    const missingCols = [];
    if (!rollKey) missingCols.push('Roll No');
    if (!nameKey) missingCols.push('Student Name');
    if (!yearKey) missingCols.push('Year');
    if (missingCols.length) {
      setMsg(fileMsgEl, `Missing column(s): <b>${missingCols.join(', ')}</b>. Found: ${escapeHtml(keys.join(', ') || 'none')}.`, 'error');
      return;
    }

    let blankRows = 0;
    json.forEach((row, i) => {
      const s = {
        excelRow: i + 2, // row 1 is the header
        rollNo: String(row[rollKey]).trim(),
        name: String(row[nameKey]).trim(),
        year: String(row[yearKey]).trim()
      };
      if (!s.rollNo && !s.name && !s.year) { blankRows++; return; }
      studentsData.push(s);
    });

    const { errors, warnings } = validateStudents(studentsData);
    let html = `Loaded <b>${studentsData.length}</b> students`;
    if (blankRows) html += ` (${blankRows} blank row${blankRows > 1 ? 's' : ''} skipped)`;
    html += '.';
    if (errors.length) {
      html += ` <b>${errors.length}</b> problem${errors.length > 1 ? 's' : ''} must be fixed in the Excel file before allocating:` + issueList(errors);
      setMsg(fileMsgEl, html, 'error');
    } else if (warnings.length) {
      html += ' Please check:' + issueList(warnings);
      setMsg(fileMsgEl, html, 'warn');
    } else {
      setMsg(fileMsgEl, html, 'ok');
    }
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
      <button type="button" class="btn secondary genTypesBtn">Generate Types</button>
      <button type="button" class="btn Clear remove" title="Remove hostel">×</button>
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

// ========= VALIDATION =========
function validateStudents(students) {
  const errors = [];
  const warnings = [];
  const seenRoll = new Map(); // normalised roll no -> first Excel row

  students.forEach(s => {
    if (!s.rollNo) errors.push(`Row ${s.excelRow}: Roll No is missing`);
    if (!s.name) errors.push(`Row ${s.excelRow}: Student Name is missing`);
    if (!s.year) errors.push(`Row ${s.excelRow}: Year is missing`);

    if (s.rollNo) {
      const key = s.rollNo.toLowerCase();
      if (seenRoll.has(key)) {
        errors.push(`Row ${s.excelRow}: Roll No ${s.rollNo} is duplicated (first seen in row ${seenRoll.get(key)})`);
      } else {
        seenRoll.set(key, s.excelRow);
      }
    }

    if (s.year && !/^[1-4]$/.test(s.year)) {
      warnings.push(`Row ${s.excelRow}: Year "${s.year}" is not 1-4 (the student will still be allocated)`);
    }
  });

  return { errors, warnings };
}

// Reads the hostel form. Returns { slots, errors, warnings }.
function readAndValidateHostels() {
  const errors = [];
  const warnings = [];
  const slots = [];
  const blocks = [...hostelsWrap.querySelectorAll('.row.card')];

  if (blocks.length === 0) {
    errors.push('Add at least one hostel (enter the number of hostels and click "Generate fields").');
    return { slots, errors, warnings };
  }

  const usedNames = new Map();

  blocks.forEach((block, hIndex) => {
    const nameInput = block.querySelector('input[type="text"]');
    const hostelName = (nameInput.value || '').trim() || `Hostel ${hIndex + 1}`;
    const label = `Hostel ${hIndex + 1} (${hostelName})`;

    const key = hostelName.toLowerCase();
    if (usedNames.has(key)) {
      errors.push(`${label}: the name is already used by Hostel ${usedNames.get(key)}. Use a different name.`);
    } else {
      usedNames.set(key, hIndex + 1);
    }

    const rtRows = [...block.querySelectorAll('.room-type-row')];
    if (rtRows.length === 0) {
      errors.push(`${label}: no room types yet. Enter the number of room types and click "Generate Types".`);
      return;
    }

    let usable = 0;
    rtRows.forEach((rtRow, rtIndex) => {
      const inputs = rtRow.querySelectorAll('input');
      const roomsRaw = inputs[0].value.trim();
      const pprRaw = inputs[1].value.trim();
      const where = `${label}, room type ${rtIndex + 1}`;

      if (roomsRaw === '' && pprRaw === '') {
        warnings.push(`${where}: left blank, so it is ignored`);
        return;
      }

      const rooms = Number(roomsRaw);
      const ppr = Number(pprRaw);
      let ok = true;
      if (roomsRaw === '' || !Number.isInteger(rooms) || rooms < 1) {
        errors.push(`${where}: "No. of rooms" must be a whole number of at least 1`);
        ok = false;
      }
      if (pprRaw === '' || !Number.isInteger(ppr) || ppr < 1) {
        errors.push(`${where}: "Persons/room" must be a whole number of at least 1`);
        ok = false;
      }
      if (ok) {
        slots.push({ hostel: hostelName, type: `${rtIndex + 1}`, rooms, ppr });
        usable++;
      }
    });

    if (usable === 0 && !errors.some(e => e.startsWith(label))) {
      errors.push(`${label}: no room type has rooms and persons/room filled in`);
    }
  });

  return { slots, errors, warnings };
}

function hideValidation() {
  setMsg(validationBox, '', '');
}

// ========= RESET / CLEAR =========
function setExportEnabled(on) {
  printBtn.disabled = !on;
  excelBtn.disabled = !on;
}

function resetResults() {
  statusEl.innerHTML = '';
  document.getElementById('resultsTbody').innerHTML = '';
  const unallocSection = document.getElementById('unallocatedSection');
  unallocSection.innerHTML = '';
  unallocSection.style.display = 'none';
  hideValidation();
  lastResult = null;
  setExportEnabled(false);
}

clearBtn.addEventListener('click', resetResults);

// ========= ALLOCATION =========
function shuffle(arr) {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

// slots: [{hostel, type, rooms, ppr}], students: [{rollNo, name, year}]
// Phase 1 keeps every room to a single year.
// Phase 2 (only if fillGaps): students still unplaced take empty cots in partly
// filled rooms, which makes those rooms "mixed".
function allocateStudents(slots, students, fillGaps) {
  const groups = {};
  students.forEach(s => { (groups[s.year] = groups[s.year] || []).push(s); });
  Object.keys(groups).forEach(y => shuffle(groups[y]));

  let yearKeys = Object.keys(groups).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  let yearIndex = 0;
  const rooms = [];

  for (const h of slots) {
    for (let n = 1; n <= h.rooms; n++) {
      const room = { hostel: h.hostel, type: h.type, roomNumber: n, ppr: h.ppr, occupants: [], mixed: false };
      rooms.push(room);
      if (yearKeys.length === 0) continue;

      yearIndex %= yearKeys.length;
      const y = yearKeys[yearIndex];
      const list = groups[y];
      while (room.occupants.length < h.ppr && list.length > 0) {
        room.occupants.push(list.shift());
      }

      if (list.length === 0) {
        delete groups[y];
        yearKeys = yearKeys.filter(k => k !== y); // next year slides into this index
      } else {
        yearIndex++;
      }
    }
  }

  let leftover = yearKeys.flatMap(y => groups[y]);

  if (fillGaps && leftover.length > 0) {
    for (const room of rooms) {
      while (leftover.length > 0 && room.occupants.length > 0 && room.occupants.length < room.ppr) {
        room.occupants.push(leftover.shift());
      }
      room.mixed = new Set(room.occupants.map(o => o.year)).size > 1;
    }
  }

  const rows = [];
  rooms.forEach(room => {
    room.occupants.forEach((s, i) => {
      rows.push({
        hostel: room.hostel, type: room.type, roomNumber: room.roomNumber, cotNo: i + 1,
        rollNo: s.rollNo, name: s.name, year: s.year, mixed: room.mixed
      });
    });
  });

  const capacity = slots.reduce((sum, h) => sum + h.rooms * h.ppr, 0);
  return {
    rows,
    rooms,
    unallocated: leftover,
    capacity,
    studentCount: students.length,
    mixedRooms: rooms.filter(r => r.mixed).length
  };
}

function renderResult(result) {
  const { rows, unallocated, capacity, studentCount, mixedRooms } = result;

  let msg = '';
  if (unallocated.length > 0) {
    msg = `⚠️ <b>${unallocated.length}</b> student(s) could not be allocated. Capacity = ${capacity}, Students = ${studentCount}`;
  } else {
    msg = `✅ All ${studentCount} students allocated. Capacity = ${capacity}, Vacant cots = ${capacity - rows.length}`;
  }
  if (mixedRooms > 0) {
    msg += `<br>ℹ️ ${mixedRooms} room(s) contain students from more than one year (marked "mixed").`;
  }
  statusEl.innerHTML = `<div>${msg}</div>`;

  const tbody = document.getElementById('resultsTbody');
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
    tr.className = `${baseClass} year-${yrClass(r.year)}`;

    const mixedTag = r.mixed ? ' <span class="mixed-tag" title="This room has students from more than one year">mixed</span>' : '';
    tr.innerHTML = `
      <td>${escapeHtml(r.hostel)}</td>
      <td>${escapeHtml(r.rollNo)}</td>
      <td>${escapeHtml(r.name)}</td>
      <td>${escapeHtml(r.type)}</td>
      <td>${r.roomNumber}</td>
      <td>${r.cotNo}</td>
      <td><span class="year-badge badge-yr-${yrClass(r.year)}">Year ${escapeHtml(r.year)}</span>${mixedTag}</td>
    `;
    tbody.appendChild(tr);
  });

  const unallocSection = document.getElementById('unallocatedSection');
  if (unallocated.length > 0) {
    unallocSection.innerHTML = `
      <div class="unalloc-header">
        <span class="unalloc-icon">⚠️</span>
        <span>Unallocated Students <span class="unalloc-count">${unallocated.length}</span></span>
      </div>
      <p class="unalloc-reason">These students could not be assigned a room due to insufficient hostel capacity.</p>
      <table class="unalloc-table">
        <thead>
          <tr><th>#</th><th>Roll No</th><th>Student Name</th><th>Year</th></tr>
        </thead>
        <tbody>
          ${unallocated.map((s, i) => `
            <tr class="year-${yrClass(s.year)}">
              <td>${i + 1}</td>
              <td>${escapeHtml(s.rollNo)}</td>
              <td>${escapeHtml(s.name)}</td>
              <td><span class="year-badge badge-yr-${yrClass(s.year)}">Year ${escapeHtml(s.year)}</span></td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
    unallocSection.style.display = 'block';
  } else {
    unallocSection.innerHTML = '';
    unallocSection.style.display = 'none';
  }
}

allocateBtn.addEventListener('click', () => {
  resetResults();

  if (studentsData.length === 0) {
    setMsg(validationBox, 'Please upload a student Excel file first.', 'error');
    return;
  }

  const studentCheck = validateStudents(studentsData);
  const hostelCheck = readAndValidateHostels();
  const errors = [...hostelCheck.errors, ...studentCheck.errors];
  const warnings = [...hostelCheck.warnings, ...studentCheck.warnings];

  if (errors.length > 0) {
    setMsg(validationBox, `<b>Please fix ${errors.length} problem${errors.length > 1 ? 's' : ''} before allocating:</b>` + issueList(errors), 'error');
    return;
  }

  lastResult = allocateStudents(hostelCheck.slots, studentsData, fillGapsInput.checked);
  renderResult(lastResult);
  setExportEnabled(true);

  if (warnings.length > 0) {
    setMsg(validationBox, '<b>Allocated, but please note:</b>' + issueList(warnings), 'warn');
  }
});

// ========= EXPORT / PRINT =========
printBtn.addEventListener('click', () => {
  if (!lastResult) return;
  document.getElementById('printMeta').textContent = `Generated on ${new Date().toLocaleString()}`;
  window.print();
});

excelBtn.addEventListener('click', () => {
  if (!lastResult) return;
  if (typeof XLSX === 'undefined') {
    setMsg(validationBox, 'The Excel library could not be loaded, so the file cannot be created. Check your internet connection and reload the page.', 'error');
    return;
  }

  const { rows, rooms, unallocated } = lastResult;
  const wb = XLSX.utils.book_new();

  const allocationSheet = XLSX.utils.aoa_to_sheet([
    ['Hostel Name', 'Roll No', 'Student Name', 'Room Type', 'Room Number', 'Cot Number', 'Year', 'Mixed Room'],
    ...rows.map(r => [r.hostel, r.rollNo, r.name, r.type, r.roomNumber, r.cotNo, r.year, r.mixed ? 'Yes' : ''])
  ]);
  allocationSheet['!cols'] = [{ wch: 18 }, { wch: 14 }, { wch: 28 }, { wch: 10 }, { wch: 13 }, { wch: 11 }, { wch: 8 }, { wch: 11 }];
  XLSX.utils.book_append_sheet(wb, allocationSheet, 'Allocation');

  // Per-hostel summary
  const summary = new Map();
  rooms.forEach(room => {
    const s = summary.get(room.hostel) || { capacity: 0, allocated: 0 };
    s.capacity += room.ppr;
    s.allocated += room.occupants.length;
    summary.set(room.hostel, s);
  });
  const summarySheet = XLSX.utils.aoa_to_sheet([
    ['Hostel Name', 'Capacity', 'Allocated', 'Vacant'],
    ...[...summary].map(([name, s]) => [name, s.capacity, s.allocated, s.capacity - s.allocated])
  ]);
  summarySheet['!cols'] = [{ wch: 18 }, { wch: 10 }, { wch: 10 }, { wch: 10 }];
  XLSX.utils.book_append_sheet(wb, summarySheet, 'Summary');

  if (unallocated.length > 0) {
    const unallocSheet = XLSX.utils.aoa_to_sheet([
      ['Roll No', 'Student Name', 'Year'],
      ...unallocated.map(s => [s.rollNo, s.name, s.year])
    ]);
    unallocSheet['!cols'] = [{ wch: 14 }, { wch: 28 }, { wch: 8 }];
    XLSX.utils.book_append_sheet(wb, unallocSheet, 'Unallocated');
  }

  XLSX.writeFile(wb, 'hostel_allocation.xlsx');
});
