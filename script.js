let sleepData = [];
let participantId = new Set();
let tabulatorTable = null; 
let isLocked = true;

const participantFilter = document.getElementById('participant-select');

// Upload page
const btnUpload = document.getElementById('nav-upload');
const pageUpload = document.getElementById('page-upload');
const fileInput = document.getElementById('file-input');
const dropZone = document.getElementById('drop-zone');
const uploadStatus = document.getElementById('upload-status');

// Edit page
const btnEdit = document.getElementById('nav-edit');
const pageEdit = document.getElementById('page-edit');
const editLock = document.getElementById('edit-lock');
const sleepNote = document.getElementById('sleep-note');

// Dashboard page
const btnDashboard = document.getElementById('nav-dashboard');
const pageDashboard = document.getElementById('page-dashboard');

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
    
    processExcelFile(file)
});

function processExcelFile(file){
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]]; // Get the first sheet            
            const arrayData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

            if(arrayData.length <= 1) {
                showStatus("Error: The Excel file contains no entries.");
                return;
            }

            const parsedResult = parseIndexBasedData(arrayData);

            if (parsedResult.error) {
                showStatus(parsedResult.error);
                return;
            }

            sleepData = parsedResult.data;
            showStatus(`Success! Parsed ${sleepData.length} entries. Navigating to editor...`);            

            // Remove any existing Tabulator instance
            if (tabulatorTable) {
                tabulatorTable.destroy();
                tabulatorTable = null;
            }

            // Get a set of unique participant ids
            if (participantId.size > 0) {
                participantId.clear();
            }
            sleepData.forEach(record => participantId.add(record.participantId));

            for (const id of participantId) {
                const option = document.createElement('option');
                option.value = id;
                option.textContent = id;
                participantFilter.appendChild(option);
            }

            sleepNote.classList.remove('hidden');
            setTimeout(() => switchPage('edit'), 1200);

        } catch (error) {
            console.error(error);
            showStatus("Error: See console for details.");
        }
    };
    reader.readAsArrayBuffer(file);
}

['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, (e) => e.preventDefault(), false);
});

['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => {
        dropZone.classList.add('border-indigo-300', 'bg-indigo-50/50');
        dropZone.classList.remove('border-slate-300', 'bg-slate-50');
    }, false);
});

['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => {
        dropZone.classList.add('border-slate-300', 'bg-slate-50');
        dropZone.classList.remove('border-indigo-300', 'bg-indigo-50/50');
    }, false);
});

dropZone.addEventListener('drop', (e) => {
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        const file = files[0];
        if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
            processExcelFile(file);
        } else {
            showStatus("Error: Invalid file format. Please drop a valid .xlsx or .xls spreadsheet.");
        }
    }
});

function parseIndexBasedData(allRows) {
    const validRecords = [];
    
    for (let i = 1; i < allRows.length; i++) {
        const row = allRows[i];

        if (row.length < 10) {
            return { 
                error: `Error: Row ${i+1} is missing columns (requires at least 10 fields).`, 
                data: null 
            };
        }

        try {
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
            validRecords.push({ ...record, ...sleepMetrics });

        } catch (rowError) {
            console.error(`Parsing error at Excel Row ${i+1}:`, rowError);
            return { 
                error: `Error: Could not parse Row ${i+1}. Please check formatting rules.`, 
                data: null 
            };
        }
    }

    return { error: null, data: validRecords };
}

// Convert Excel date values into Luxon DateTime 
function formatExcelDate(val) {
    if (val === undefined || val === null || val === '') return null;

    let dateTime; 

    // JS Date object
    if (val instanceof Date) {
        dateTime = luxon.DateTime.fromJSDate(val);
    }    
    
    // Number (Excel serial date)
    else if (typeof val === 'number') {
        try {
            const parsedJsDate = XLSX.utils.parse_date(val); 
            dateTime = luxon.DateTime.fromJSDate(parsedJsDate);
        } catch (error) {
            console.error("Luxon: Failed parsing Excel serial number:", val, error);
            return null;
        }
    }

    // String (e.g., "2026-07-01" or "07/01/2026")
    else if (typeof val === 'string') {
        const cleanedStr = val.trim();

        // Standard ISO format yyyy-MM-dd
        dateTime = luxon.DateTime.fromISO(cleanedStr);

        // Parse with dd/MM/yyyy format then MM/dd/yyyy format 
        if (!dateTime.isValid) {
            dateTime = luxon.DateTime.fromFormat(cleanedStr, 'dd/MM/yyyy'); 
        }
        if (!dateTime.isValid) {
            dateTime = luxon.DateTime.fromFormat(cleanedStr, 'MM/dd/yyyy'); 
        }
        
        // JS Date
        if (!dateTime.isValid) {
            dateTime = luxon.DateTime.fromJSDate(new Date(cleanedStr));
        }
    }

    return (dateTime && dateTime.isValid) ? dateTime : null;
}

// Convert Excel time values into Luxon DateTime 
function formatExcelTime(val) {
    if (val === undefined || val === null || val === '') return null;

    let dateTime;

    // JS Date object
    if (val instanceof Date) {
        dateTime = luxon.DateTime.fromObject(
            {
                year: 1970,
                month: 1,
                day: 1,
                hour: val.getHours(),
                minute: val.getMinutes(),
                second: 0,
                millisecond: 0
            },
            { zone: 'UTC' }
        );
    }

    // Number (Excel decimal day fraction)
    else if (typeof val === 'number') {
        const totalMinutes = Math.round(val * 24 * 60);
        const hrs = Math.floor(totalMinutes / 60) % 24;
        const mins = totalMinutes % 60;

        dateTime = luxon.DateTime.fromObject(
            {
                year: 1970,
                month: 1,
                day: 1,
                hour: hrs,
                minute: mins,
                second: 0,
                millisecond: 0
            },
            { zone: 'UTC' }
        );
    }

    // String
    else if (typeof val === 'string') {
        const cleanedStr = val.trim();
        if (!cleanedStr.includes(':')) return null;

        dateTime = luxon.DateTime.fromFormat(`1970-01-01 ${cleanedStr}`, 'yyyy-MM-dd HH:mm', { zone: 'UTC' });

        if (!dateTime.isValid) {
            dateTime = luxon.DateTime.fromFormat(`1970-01-01 ${cleanedStr}`, 'yyyy-MM-dd hh:mm a', { zone: 'UTC' });
        }
    }

    return (dateTime && dateTime.isValid) ? dateTime : null;
}

function calculateSleepMetrics(record) {
    const onBed = record.timeOnBed;
    const sleep = record.sleepTime;
    const wake = record.wakeTime;
    const offBed = record.timeOffBed;
    const sol = record.sol || 0;
    const waso = record.waso || 0;

    let tst = null;
    let tib = null;
    let se = null;
    let mst = null;

    if (wake > sleep) {
        tst = wake.diff(sleep, 'minutes').minutes - sol - waso;
    } else if (wake < sleep) {
        tst = wake.plus({ days: 1 }).diff(sleep, 'minutes').minutes - sol - waso;
    }

    if (offBed > onBed) {
        tib = offBed.diff(onBed, 'minutes').minutes;
    } else if (offBed < onBed) {
        tib = offBed.plus({ days: 1 }).diff(onBed, 'minutes').minutes; 
    }

    if (tst !== null && tib !== null && tib !== 0) {
        se = tst / tib;
    }

    if (tib !== null) {
            const midSleepRaw = onBed.plus({ minutes: tib / 2 });
            
            mst = luxon.DateTime.fromObject({
                year: 1970,
                month: 1,
                day: 1,
                hour: midSleepRaw.hour,
                minute: midSleepRaw.minute,
                second: 0,
                millisecond: 0
            }, { zone: 'UTC' });
        }

    return { tst, tib, se, mst, isValidEntry : validateEntry(tst, tib, se) };
}

function validateEntry(tst, tib, se) {
    // Checking TST
    if (tst <= 0 || tst > 16 * 60) return false;
    
    // Checking TIB
    if (tib <= 0 || tib > 16 * 60 || tst > tib) return false;

    // Checking SE
    if (se <= 0 || se > 1) return false;

    return true;
}

function checkEditMode(cell) {
    return isLocked ? false : true; 
}

function initTabulator() {
    if (sleepData.length === 0 || tabulatorTable) return;

    const dateOpts = { 
        editor: "date", 
        editorParams: { format: true }, 
        headerSort: false, 
        editable: checkEditMode, 
        formatter: "datetime", 
        minWidth: 120,
        formatterParams: { inputFormat: true, outputFormat: "yyyy-MM-dd" } 
    };
    const timeOpts = { 
        editor: timeEditor,
        headerSort: false, 
        editable: checkEditMode, 
        formatter: "datetime", 
        formatterParams: { inputFormat: true, outputFormat: "HH:mm" } 
    };
    const metricOpts = { formatter: "money", hozAlign: "right", headerSort: false, editable: false };

    tabulatorTable = new Tabulator("#data-table", {
        data: sleepData,
        layout: "fitColumns",
        pagination: "local",
        paginationSize: 18,
        scrollToRowPosition: "bottom",
        rowFormatter: function(row) {
            if (row.getData().isValidEntry === false) {
                row.getElement().classList.add("!bg-red-100");
            } else {
                row.getElement().classList.remove("!bg-red-100");
            }
        },
        columns: [
            {title: "ID", field: "participantId", editor: "input", sorter: "string", editable: checkEditMode, minWidth: 100},
            {title: "Date", field: "date", ...dateOpts},
            {title: "OnBed", field: "timeOnBed", ...timeOpts},
            {title: "SleepTime", field: "sleepTime", ...timeOpts, minWidth: 85},
            {title: "SOL", field: "sol", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "NOA", field: "noa", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "WASO", field: "waso", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "WakeTime", field: "wakeTime", ...timeOpts, minWidth: 80},
            {title: "OffBed", field: "timeOffBed", ...timeOpts},
            {title: "SQ", field: "quality", editor: "number", hozAlign: "right", headerSort: false, editable: checkEditMode},
            {title: "TST", field: "tst", formatterParams: { precision: 0, symbol: "" }, ...metricOpts},
            {title: "TIB", field: "tib", formatterParams: { precision: 0, symbol: "" }, ...metricOpts},
            {title: "SE", field: "se", formatterParams: { precision: 2, symbol: "" }, ...metricOpts},
            {title: "MST", field: "mst", formatter: "datetime", formatterParams: { inputFormat: true, outputFormat: "HH:mm" }, headerSort: false, editable: false}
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

participantFilter.addEventListener('change', () => {
    const selectedId = participantFilter.value;
    if (selectedId === "") {
        if (tabulatorTable) {
            tabulatorTable.clearFilter();
        }
        updateDashboardMetrics(selectedId);
    } else {
        if (tabulatorTable) {
            tabulatorTable.setFilter("participantId", "=", selectedId);
        }
        updateDashboardMetrics(selectedId);
    }
});

function updateDashboardMetrics(participantId) {
    function setMetrics(metricsArray) {
        metrics = metricsArray ?? {
            "completion-rate": "0/0",
            "start-date": "2000-00-00",
            "end-date-4": "Week 4: 2000-00-00",
            "end-date-8": "Week 8: 2000-00-00",
            "missing-days": "0",
            "invalid-days": "0",
            "duplicate-days": "0",
            "duplicate-entries": "0"
        }
        
        Object.entries(metrics).forEach(([id, value]) => {
            const element = document.getElementById(id);
            if (element) {
                element.textContent = value ?? "";
            }
        });
    }

    if (!participantId || sleepData.length === 0) {
        setMetrics();
        return;
    }

    const filteredData = sleepData.filter(
        record => record.participantId === participantId && record.date && record.date.isValid
    );
    
    const totalRows = filteredData.length;
    if (totalRows === 0) {
        setMetrics();
        return;
    }

    const startDate = luxon.DateTime.min(...filteredData.map(row => row.date)); // first entry
    const endDate = luxon.DateTime.max(...filteredData.map(row => row.date)); // latest entry
    const calendarSpanDays = endDate.diff(startDate, 'days').days + 1;
    
    // Group rows by calendar date
    const dayMap = new Map();

    filteredData.forEach(r => {
        const dateStr = r.date.toISODate();
        if (!dayMap.has(dateStr)) dayMap.set(dateStr, []);
        dayMap.get(dateStr).push(r);
    });

    // Check invalid days and duplicates
    let validDaysCount = 0;
    let invalidDaysCount = 0;
    let duplicateDaysCount = 0;
    let totalDuplicateRows = 0;

    dayMap.forEach((dayRows) => {
        if (dayRows.length > 1) {
            duplicateDaysCount++;
            totalDuplicateRows += (dayRows.length - 1);
        }

        // Mark a day as valid if there is at least one valid entry 
        const hasValidRow = dayRows.some(r => r.isValidEntry !== false);
        if (hasValidRow) {
            validDaysCount++;
        } else {
            invalidDaysCount++;
        }
    });

    const loggedDaysCount = dayMap.size;
    const missingDaysCount = Math.max(0, calendarSpanDays - loggedDaysCount);

    const expected4wDate = startDate.plus({ weeks: 4 }).minus({ days: 1 });
    const expected8wDate = startDate.plus({ weeks: 8 }).minus({ days: 1 });

    setMetrics({
        "completion-rate": `${validDaysCount}/${calendarSpanDays}`,
        "start-date": startDate.toFormat('yyyy-MM-dd'),
        "end-date-4": `Week 4: ${expected4wDate.toFormat('yyyy-MM-dd')}`,
        "end-date-8": `Week 8: ${expected8wDate.toFormat('yyyy-MM-dd')}`,
        "missing-days": missingDaysCount,
        "invalid-days": invalidDaysCount,
        "duplicate-days": duplicateDaysCount,
        "duplicate-entries": totalDuplicateRows
    })
}

var timeEditor = function(cell, onRendered, success, cancel, editorParams){
    var editor = document.createElement("input");
    editor.setAttribute("type", "time");

    editor.style.padding = "3px";
    editor.style.width = "100%";
    editor.style.boxSizing = "border-box";

    // Get the corresponding luxon value 
    editor.value = cell.getValue().toFormat("HH:mm");

    onRendered(function(){
        editor.focus();
        editor.style.css = "100%";
    });

    function successFunc(){
        // Update the value in the table 
        success(luxon.DateTime.fromFormat(`1970-01-01 ${editor.value}`, 'yyyy-MM-dd HH:mm', { zone: 'UTC' }));
    }

    editor.addEventListener("change", successFunc);
    editor.addEventListener("blur", successFunc);

    return editor;
};