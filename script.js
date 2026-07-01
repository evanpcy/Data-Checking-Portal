let sleepData = [];
let tabulatorTable = null; 
let isLocked = true;

const btnUpload = document.getElementById('nav-upload');
const pageUpload = document.getElementById('page-upload');
const btnEdit = document.getElementById('nav-edit');
const pageEdit = document.getElementById('page-edit');
const btnDashboard = document.getElementById('nav-dashboard');
const pageDashboard = document.getElementById('page-dashboard');

const editLock = document.getElementById('edit-lock');

const fileInput = document.getElementById('file-input');
const uploadStatus = document.getElementById('upload-status');

// Navigation
btnUpload.addEventListener('click', () => switchPage('upload'));
btnEdit.addEventListener('click', () => switchPage('edit'));
btnDashboard.addEventListener('click', () => switchPage('dashboard'));

function switchPage(page) {
    [btnUpload, btnEdit, btnDashboard].forEach(btn => btn.classList.remove('active'));
    [pageUpload, pageEdit, pageDashboard].forEach(p => p.classList.add('hidden'));

    if (page === 'upload') {
        pageUpload.classList.remove('hidden');
        btnUpload.classList.add('active');
    } else if (page === 'edit') {
        pageEdit.classList.remove('hidden');
        btnEdit.classList.add('active');
        initTabulator();
    } else {
        pageDashboard.classList.remove('hidden');
        btnDashboard.classList.add('active');
    }
}

// Show status messages 
function showStatus(message) {
    uploadStatus.textContent = message;
    uploadStatus.className = "text-center mt-4 font-medium"; 
}

// Parse input Excel file and extract sleep diary data
fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]]; // Get the first sheet            
            const arrayData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            console.log(arrayData)

            if(arrayData.length <= 1) {
                showStatus("Error: The Excel file contains no entries.");
                return;
            }

            sleepData = parseIndexBasedData(arrayData.slice(1));
            showStatus(`Success! Parsed ${sleepData.length} entries. Navigating to editor...`);            
            
            // Remove any existing Tabulator instance
            if (tabulatorTable) {
                tabulatorTable.destroy();
                tabulatorTable = null;
            }

            setTimeout(() => switchPage('edit'), 1200);

        } catch (error) {
            console.error(error);
            showStatus("Error: See console for details.");
        }
    };
    reader.readAsArrayBuffer(file);
});

function parseIndexBasedData(rows) {
    return rows.map(row => {
        if (row.length < 10) return null; // Discard invalid rows missing core data

        const record = {
            participantId: row[0] !== undefined ? String(row[0]).trim() : 'Unknown',
            date: formatExcelDate(row[1]),
            timeOnBed: formatExcelTime(row[2]),
            sleepTime: formatExcelTime(row[3]),
            sol: parseFloat(row[4]),
            noa: parseInt(row[5]),
            waso: parseFloat(row[6]),
            wakeTime: formatExcelTime(row[7]),
            timeOffBed: formatExcelTime(row[8]),
            quality: parseFloat(row[9])
        };

        const sleepMetrics = calculateSleepMetrics(record);
        return { ...record, ...sleepMetrics };
    });
}

// Converts Excel date values into yyyy-MM-dd formats */
function formatExcelDate(val) {
    if (!val) return 'Unknown';
    let dateFormatter = new Intl.DateTimeFormat('en-CA', { year: 'numeric', month: '2-digit', day: '2-digit' });
    // Date
    if (val instanceof Date) return dateFormatter.format(val);
    // Number (Excel serial date)
    if (typeof val === 'number') {
        const dateObj = XLSX.utils.parse_date(val);
        return dateFormatter.format(dateObj);
    }
    // String
    return String(val).trim();
}

// Converts Excel time values into HH:mm formats */
function formatExcelTime(val) {
    if (val === undefined || val === null) return '';
    // Options for 24-hour format
    const options = { hour: '2-digit', minute: '2-digit', hour12: false };
    // Date 
    if (val instanceof Date) return val.toLocaleTimeString('en-US', options); 
    // Number (Excel decimal day fraction)
    if (typeof val === 'number') {
        const totalMinutes = Math.round(val * 24 * 60);
        const hrs = Math.floor(totalMinutes / 60) % 24;
        const mins = totalMinutes % 60;
        return `${hrs.toString().padStart(2, '0')}:${mins.toString().padStart(2, '0')}`;
    }
    // String
    let str = String(val).trim();
    if (str.includes(':')) {
        let date = new Date(`01/01/1970 ${str}`);
        return date.toLocaleTimeString('en-US', options);
    }
    return str;
}

function calculateSleepMetrics(record) {
    // Converts HH:mm time strings into minutes since 00:00
    const parseTime = (timeStr) => {
        if (!timeStr) return null;
        const [hours, minutes] = timeStr.split(':').map(Number);
        return hours * 60 + minutes;
    };

    const onBed = parseTime(record.timeOnBed);
    const sleep = parseTime(record.sleepTime);
    const wake = parseTime(record.wakeTime);
    const offBed = parseTime(record.timeOffBed);
    const sol = record.sol || 0;
    const waso = record.waso || 0;

    let tst = null;
    let tib = null;
    let se = null;

    if (sleep !== null && wake !== null) {
        tst = wake - sleep - sol - waso;
        if (tst < 0) tst += 24 * 60;
    }

    if (onBed !== null && offBed !== null) {
        tib = offBed - onBed;
        if (tib < 0) tib += 24 * 60;
    }

    if (tst !== null && tib !== null && tib !== 0) {
        se = tst / tib;
    }

    return { tst, tib, se };
}

function checkEditMode(cell) {
    return isLocked ? false : true; 
}

function initTabulator() {
    if (sleepData.length === 0 || tabulatorTable) return;

    tabulatorTable = new Tabulator("#data-table", {
        data: sleepData,
        layout: "fitData",
        pagination: "local",
        paginationSize: 18,
        scrollToRowPosition: "bottom",
        columns: [
            {title: "ID", field: "participantId", editor: "input", sorter: "string", editable: checkEditMode},
            {title: "Date", field: "date", editor: "input", sorter: "string", editable: checkEditMode},
            {title: "OnBed", field: "timeOnBed", editor: "input", headerSort: false, editable: checkEditMode},
            {title: "SleepTime", field: "sleepTime", editor: "input", headerSort: false, editable: checkEditMode},
            {title: "SOL", field: "sol", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "NOA", field: "noa", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "WASO", field: "waso", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "WakeTime", field: "wakeTime", editor: "input", headerSort: false, editable: checkEditMode},
            {title: "OffBed", field: "timeOffBed", editor: "input", headerSort: false, editable: checkEditMode},
            {title: "SQ", field: "quality", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "TST", field: "tst", formatter: "number", hozAlign: "right", headerSort: false, editable: false},
            {title: "TIB", field: "tib", formatter: "number", hozAlign: "right", headerSort: false, editable: false},
            {title: "SE", field: "se", formatter: "money", formatterParams: { precision: 2, symbol: "" }, hozAlign: "right", headerSort: false, editable: false}
        ],
    });

    // Update sleepData after any cell edit
    tabulatorTable.on("cellEdited", function(cell) {
        const rowData = cell.getData();
        const updatedRow = {
            ...rowData,
            ...calculateSleepMetrics({
                timeOnBed: rowData.timeOnBed,
                sleepTime: rowData.sleepTime,
                wakeTime: rowData.wakeTime,
                timeOffBed: rowData.timeOffBed
            })
        };
        cell.getRow().update(updatedRow);
        sleepData = tabulatorTable.getData();
    });
}

editLock.addEventListener('click', () => {
    isLocked = !isLocked;
    editLock.textContent = isLocked ? "Locked" : "Unlocked";
    editLock.classList.toggle('bg-indigo-700', isLocked);
    editLock.classList.toggle('bg-red-600', !isLocked);
});
