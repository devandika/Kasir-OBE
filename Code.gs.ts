const FOLDER_NOTA_NAME = "Nota_Belanja_Kasir_OBE";
const PUSH_TOPIC = "geprek_sync_AKfycbxcujp0SqlErsNDAs9V";
const TIMEZONE_WIB = "Asia/Jakarta";
const SEMPOL_PRICE = 1000;

const TABLE_HEADERS = [
    "Tanggal Transaksi",
    "Waktu Input",
    "Tipe",
    "Nama Item / Keterangan",
    "Berat (Opsional)",
    "Nominal (Rp)",
    "Link Foto Nota",
    "Total Harian (Rp)"
];

const ORDER_HEADERS = [
    "Tanggal",
    "Waktu",
    "Rincian Pesanan",
    "Nasi Ayam Krispy",
    "Nasi Ayam Bawang",
    "Ayam Krispy Geprek",
    "Ayam Bawang Geprek",
    "Ayam Krispy Utuh",
    "Ayam Bawang Utuh",
    "+ Usus",
    "+ Kulit",
    "+ Sambel",
    "+ Nasi Putih",
    "Total Porsi",
    "Total Bayar (Rp)",
    "Total Harian (Rp)",
    "Metode Bayar"
];

const SEMPOL_HEADERS = [
    "Tanggal",
    "Waktu",
    "Rincian Sempol",
    "Jumlah Sempol",
    "Harga Satuan (Rp)",
    "Total Bayar (Rp)",
    "Total Sempol Harian",
    "Total Harian (Rp)",
    "Metode Bayar"
];

const STOK_HEADERS = [
    "Tanggal",
    "Ayam Krispy Awal",
    "Ayam Bawang Awal",
    "Sempol Awal",
    "Waktu Update"
];

function buatHeaderTabel() {
    const sheet = getOrInitSheet();
    const orderSheet = getOrInitOrderSheet();
    const sempolSheet = getOrInitSempolSheet();
    rapikanJedaHarianLog(sheet);
    rapikanJedaHarianPesanan(orderSheet);
    rapikanJedaHarianSempol(sempolSheet);
    rapikanUrutanTab();
}

function getOrInitSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Log_Transaksi");
    if (!sheet) sheet = ss.insertSheet("Log_Transaksi");

    if (sheet.getLastRow() === 0) {
        sheet.appendRow(TABLE_HEADERS);
        formatHeaderStyle(sheet, TABLE_HEADERS);
    } else {
        const firstCell = String(sheet.getRange(1, 1).getDisplayValue()).trim();
        const lastCol = sheet.getLastColumn();
        if (firstCell !== TABLE_HEADERS[0] || lastCol < TABLE_HEADERS.length) {
            if (firstCell !== TABLE_HEADERS[0]) sheet.insertRowBefore(1);
            sheet.getRange(1, 1, 1, TABLE_HEADERS.length).setValues([TABLE_HEADERS]);
            formatHeaderStyle(sheet, TABLE_HEADERS);
        }
    }
    return sheet;
}

function getOrInitOrderSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Ayam");
    if (!sheet) {
        sheet = ss.getSheetByName("Pesanan");
        if (sheet) {
            sheet.setName("Ayam");
        } else {
            sheet = ss.insertSheet("Ayam");
        }
    }

    if (sheet.getLastRow() === 0) {
        sheet.appendRow(ORDER_HEADERS);
        formatOrderHeaderStyle(sheet);
    } else {
        const firstCell = String(sheet.getRange(1, 1).getDisplayValue()).trim();
        const lastCol = sheet.getLastColumn();
        const col10Header = lastCol >= 10 ? String(sheet.getRange(1, 10).getDisplayValue() || "").trim().toLowerCase() : "";
        const needsHeaderMigration = (firstCell === ORDER_HEADERS[0] && (lastCol < ORDER_HEADERS.length || !col10Header.includes("usus")));
        if (needsHeaderMigration && sheet.getLastRow() > 1) {
            rapikanJedaHarianPesanan(sheet, true);
        } else if (firstCell !== ORDER_HEADERS[0] || lastCol < ORDER_HEADERS.length || needsHeaderMigration) {
            if (firstCell !== ORDER_HEADERS[0]) sheet.insertRowBefore(1);
            sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
            formatOrderHeaderStyle(sheet);
        }
    }
    return sheet;
}

function getOrInitSempolSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Sempol");
    if (!sheet) sheet = ss.insertSheet("Sempol");

    if (sheet.getLastRow() === 0) {
        sheet.appendRow(SEMPOL_HEADERS);
        formatSempolHeaderStyle(sheet);
    } else {
        const firstCell = String(sheet.getRange(1, 1).getDisplayValue()).trim();
        const lastCol = sheet.getLastColumn();
        if (firstCell !== SEMPOL_HEADERS[0] || lastCol < SEMPOL_HEADERS.length) {
            if (firstCell !== SEMPOL_HEADERS[0]) sheet.insertRowBefore(1);
            sheet.getRange(1, 1, 1, SEMPOL_HEADERS.length).setValues([SEMPOL_HEADERS]);
            formatSempolHeaderStyle(sheet);
        }
    }
    return sheet;
}

function formatStokHeaderStyle(sheet) {
    const headerRange = sheet.getRange(1, 1, 1, STOK_HEADERS.length);
    headerRange
        .setValues([STOK_HEADERS])
        .setFontWeight("bold")
        .setBackground("#18181B")
        .setFontColor("#FFFFFF")
        .setHorizontalAlignment("center")
        .setVerticalAlignment("middle");
    sheet.setRowHeight(1, 32);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 145);
    sheet.setColumnWidth(3, 145);
    sheet.setColumnWidth(4, 120);
    sheet.setColumnWidth(5, 110);
}

function getOrInitStokSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Stok_Harian");
    if (!sheet) sheet = ss.insertSheet("Stok_Harian");

    if (sheet.getLastRow() === 0) {
        sheet.appendRow(STOK_HEADERS);
        formatStokHeaderStyle(sheet);
    } else {
        const firstCell = String(sheet.getRange(1, 1).getDisplayValue()).trim();
        const lastCol = sheet.getLastColumn();
        if (firstCell !== STOK_HEADERS[0] || lastCol < STOK_HEADERS.length) {
            if (firstCell !== STOK_HEADERS[0]) sheet.insertRowBefore(1);
            sheet.getRange(1, 1, 1, STOK_HEADERS.length).setValues([STOK_HEADERS]);
            formatStokHeaderStyle(sheet);
        }
    }
    return sheet;
}

function parseNullableStockVal(raw) {
    if (raw === null || raw === undefined) return null;
    const s = String(raw).trim();
    if (s === "") return null;
    const n = Number(s.replace(/[^\d.-]/g, ""));
    if (!isFinite(n) || isNaN(n) || n < 0) return null;
    return Math.floor(n);
}

function bacaStokHarian(stokSheet) {
    const out = {};
    if (!stokSheet) return out;
    const lr = stokSheet.getLastRow();
    if (lr <= 1) return out;
    const rawVals = stokSheet.getRange(2, 1, lr - 1, STOK_HEADERS.length).getValues();
    const dispVals = stokSheet.getRange(2, 1, lr - 1, STOK_HEADERS.length).getDisplayValues();
    for (let i = 0; i < rawVals.length; i++) {
        const dStr = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
        if (!dStr) continue;
        const ayamKrispy = parseNullableStockVal(dispVals[i][1]);
        const ayamBawang = parseNullableStockVal(dispVals[i][2]);
        const sempol = parseNullableStockVal(dispVals[i][3]);
        if (ayamKrispy === null && ayamBawang === null && sempol === null) continue;
        out[dStr] = {
            ayamKrispy: ayamKrispy,
            ayamBawang: ayamBawang,
            sempol: sempol,
            updatedAt: String(dispVals[i][4] || "").replace(/^'+/, "").trim()
        };
    }
    return out;
}

function simpanStokHarian(target) {
    if (!target) return { status: "INVALID" };
    const dateStr = normalizeDateStr(target.date);
    if (!dateStr) return { status: "INVALID" };
    const mk = dateStr.slice(0, 7);
    if (isMonthArchived(mk)) {
        return archiveUpsertStok(mk, target);
    }

    const stokSheet = getOrInitStokSheet();
    const lr = stokSheet.getLastRow();
    let existingRow = -1;
    let curKrispy = null;
    let curBawang = null;
    let curSempol = null;

    if (lr > 1) {
        const rawVals = stokSheet.getRange(2, 1, lr - 1, STOK_HEADERS.length).getValues();
        const dispVals = stokSheet.getRange(2, 1, lr - 1, STOK_HEADERS.length).getDisplayValues();
        for (let i = rawVals.length - 1; i >= 0; i--) {
            const rDate = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
            if (rDate === dateStr) {
                existingRow = i + 2;
                curKrispy = parseNullableStockVal(dispVals[i][1]);
                curBawang = parseNullableStockVal(dispVals[i][2]);
                curSempol = parseNullableStockVal(dispVals[i][3]);
                break;
            }
        }
    }

    const nextKrispy = Object.prototype.hasOwnProperty.call(target, "ayamKrispy")
        ? parseNullableStockVal(target.ayamKrispy)
        : curKrispy;
    const nextBawang = Object.prototype.hasOwnProperty.call(target, "ayamBawang")
        ? parseNullableStockVal(target.ayamBawang)
        : curBawang;
    const nextSempol = Object.prototype.hasOwnProperty.call(target, "sempol")
        ? parseNullableStockVal(target.sempol)
        : curSempol;

    const updatedAt = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm");

    if (nextKrispy === null && nextBawang === null && nextSempol === null) {
        if (existingRow > 1) {
            safeDeleteSingleRow(stokSheet, existingRow, STOK_HEADERS.length);
            SpreadsheetApp.flush();
        }
        return {
            status: "STOK_SAVED",
            date: dateStr,
            ayamKrispy: null,
            ayamBawang: null,
            sempol: null,
            updatedAt: updatedAt
        };
    }

    const rowData = [
        dateStr,
        nextKrispy === null ? "" : nextKrispy,
        nextBawang === null ? "" : nextBawang,
        nextSempol === null ? "" : nextSempol,
        updatedAt
    ];
    const targetRow = existingRow > 1 ? existingRow : lr + 1;
    const range = stokSheet.getRange(targetRow, 1, 1, STOK_HEADERS.length);
    stokSheet.getRange(targetRow, 1).setNumberFormat("@");
    stokSheet.getRange(targetRow, 5).setNumberFormat("@");
    range.setValues([rowData]);
    range.setHorizontalAlignment("center").setVerticalAlignment("middle");
    SpreadsheetApp.flush();

    return {
        status: "STOK_SAVED",
        date: dateStr,
        ayamKrispy: nextKrispy,
        ayamBawang: nextBawang,
        sempol: nextSempol,
        updatedAt: updatedAt
    };
}

function safeClearDataRows(sheet, numCols) {
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return;
    if (sheet.getMaxRows() <= lastRow) {
        try {
            sheet.insertRowAfter(lastRow);
        } catch (e) { }
    }
    if (lastRow > 2) {
        try {
            sheet.deleteRows(3, lastRow - 2);
        } catch (e) { }
    }
    try {
        const r2 = sheet.getRange(2, 1, 1, numCols);
        r2.clearContent();
        r2.clearFormat();
        r2.clearNote();
    } catch (e) { }
}

function safeDeleteSingleRow(sheet, rowIdx, numCols) {
    if (sheet.getMaxRows() <= 2 && rowIdx === 2) {
        try {
            sheet.insertRowAfter(2);
        } catch (e) { }
    }
    try {
        sheet.deleteRow(rowIdx);
    } catch (e) {
        const r = sheet.getRange(rowIdx, 1, 1, numCols);
        r.clearContent();
        r.clearFormat();
        r.clearNote();
    }
}

function formatHeaderStyle(sheet, headers) {
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
        .setValues([headers])
        .setFontWeight("bold")
        .setFontSize(10)
        .setBackground("#18181B")
        .setFontColor("#FFFFFF")
        .setHorizontalAlignment("center")
        .setVerticalAlignment("middle")
        .setBorder(true, true, true, true, true, true, "#3F3F46", SpreadsheetApp.BorderStyle.SOLID);

    sheet.setRowHeight(1, 36);
    sheet.setFrozenRows(1);
}

function formatOrderHeaderStyle(sheet) {
    const maxCols = sheet.getLastColumn();
    if (maxCols > ORDER_HEADERS.length) {
        try {
            sheet.deleteColumns(ORDER_HEADERS.length + 1, maxCols - ORDER_HEADERS.length);
        } catch (delErr) {
            sheet.getRange(1, ORDER_HEADERS.length + 1, sheet.getMaxRows(), maxCols - ORDER_HEADERS.length)
                .clearContent()
                .clearFormat();
        }
    }
    const headerRange = sheet.getRange(1, 1, 1, ORDER_HEADERS.length);
    headerRange
        .setValues([ORDER_HEADERS])
        .setFontWeight("bold")
        .setFontSize(10)
        .setBackground("#C2410C")
        .setFontColor("#FFFFFF")
        .setHorizontalAlignment("center")
        .setVerticalAlignment("middle")
        .setBorder(true, true, true, true, true, true, "#9A3412", SpreadsheetApp.BorderStyle.SOLID);

    sheet.setRowHeight(1, 36);
    sheet.setFrozenRows(1);
    applyOrderYellowConditionalFormatting(sheet);
}

function formatSempolHeaderStyle(sheet) {
    const maxCols = sheet.getLastColumn();
    if (maxCols > SEMPOL_HEADERS.length) {
        try {
            sheet.deleteColumns(SEMPOL_HEADERS.length + 1, maxCols - SEMPOL_HEADERS.length);
        } catch (delErr) {
            sheet.getRange(1, SEMPOL_HEADERS.length + 1, sheet.getMaxRows(), maxCols - SEMPOL_HEADERS.length)
                .clearContent()
                .clearFormat();
        }
    }
    const headerRange = sheet.getRange(1, 1, 1, SEMPOL_HEADERS.length);
    headerRange
        .setValues([SEMPOL_HEADERS])
        .setFontWeight("bold")
        .setFontSize(10)
        .setBackground("#EA580C")
        .setFontColor("#FFFFFF")
        .setHorizontalAlignment("center")
        .setVerticalAlignment("middle")
        .setBorder(true, true, true, true, true, true, "#9A3412", SpreadsheetApp.BorderStyle.SOLID);

    sheet.setRowHeight(1, 36);
    sheet.setFrozenRows(1);
    applySempolYellowConditionalFormatting(sheet);
}

function applyOrderYellowConditionalFormatting(sheet) {
    try {
        const rules = sheet.getConditionalFormatRules() || [];
        const targetRange = sheet.getRange("D2:N");
        let updatedExisting = false;
        let hasValidRule = false;
        for (let i = 0; i < rules.length; i++) {
            const cond = rules[i].getBooleanCondition && rules[i].getBooleanCondition();
            if (cond && cond.getCriteriaType() === SpreadsheetApp.BooleanCriteria.NUMBER_GREATER_THAN_OR_EQUAL_TO) {
                hasValidRule = true;
                if (typeof rules[i].getRanges === "function") {
                    const rngs = rules[i].getRanges() || [];
                    const isOldRange = rngs.some(rg => typeof rg.getA1Notation === "function" && rg.getA1Notation() === "D2:L");
                    if (isOldRange && typeof rules[i].copy === "function") {
                        rules[i] = rules[i].copy().setRanges([targetRange]).build();
                        updatedExisting = true;
                    }
                }
            }
        }
        if (!hasValidRule) {
            const yellowRule = SpreadsheetApp.newConditionalFormatRule()
                .whenNumberGreaterThanOrEqualTo(1)
                .setBackground("#FEF08A")
                .setFontColor("#713F12")
                .setBold(true)
                .setRanges([targetRange])
                .build();
            rules.push(yellowRule);
            sheet.setConditionalFormatRules(rules);
        } else if (updatedExisting) {
            sheet.setConditionalFormatRules(rules);
        }
    } catch (e) { }
}

function applySempolYellowConditionalFormatting(sheet) {
    try {
        const rules = sheet.getConditionalFormatRules() || [];
        const hasRule = rules.some(r => {
            const cond = r.getBooleanCondition();
            return cond && cond.getCriteriaType() === SpreadsheetApp.BooleanCriteria.NUMBER_GREATER_THAN_OR_EQUAL_TO;
        });
        if (!hasRule) {
            const range = sheet.getRange("D2:D");
            const yellowRule = SpreadsheetApp.newConditionalFormatRule()
                .whenNumberGreaterThanOrEqualTo(1)
                .setBackground("#FEF08A")
                .setFontColor("#713F12")
                .setBold(true)
                .setRanges([range])
                .build();
            rules.push(yellowRule);
            sheet.setConditionalFormatRules(rules);
        }
    } catch (e) { }
}

function normalizeDateStr(val) {
    if (!val) return "";
    if (Object.prototype.toString.call(val) === "[object Date]") {
        return Utilities.formatDate(val, TIMEZONE_WIB, "yyyy-MM-dd");
    }
    const s = String(val).replace(/^'+/, "").trim();
    if (!s) return "";
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (dmy) {
        return dmy[3] + "-" + dmy[2].padStart(2, "0") + "-" + dmy[1].padStart(2, "0");
    }
    const parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
        return Utilities.formatDate(parsed, TIMEZONE_WIB, "yyyy-MM-dd");
    }
    return s;
}

function normalizeDateStrCached(val, cacheObj) {
    if (val === null || val === undefined || val === "") return "";
    if (typeof val === "string") {
        if (Object.prototype.hasOwnProperty.call(cacheObj, val)) {
            return cacheObj[val];
        }
        const res = normalizeDateStr(val);
        cacheObj[val] = res;
        return res;
    }
    return normalizeDateStr(val);
}

// =======================================================
// 0. VERSI DATA, CHUNKED CACHE & ARSIP BULANAN GABUNGAN
// =======================================================
const MONTH_NAMES_ID = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
];

const ARCHIVE_DATA_START_ROW = 3; // Baris 1: judul blok merged, Baris 2: header kolom, Baris 3+: data
const ARCHIVE_BLOCKS = {
    log: { key: "log", title: "LOG TRANSAKSI", startCol: 1, numCols: TABLE_HEADERS.length, headers: TABLE_HEADERS, sepColAfter: 9, bannerBg: "#18181B", headerBg: "#27272A", borderColor: "#3F3F46" },
    order: { key: "order", title: "AYAM", startCol: 10, numCols: ORDER_HEADERS.length, headers: ORDER_HEADERS, sepColAfter: 27, bannerBg: "#C2410C", headerBg: "#C2410C", borderColor: "#9A3412" },
    sempol: { key: "sempol", title: "SEMPOL", startCol: 28, numCols: SEMPOL_HEADERS.length, headers: SEMPOL_HEADERS, sepColAfter: 37, bannerBg: "#EA580C", headerBg: "#EA580C", borderColor: "#9A3412" },
    stok: { key: "stok", title: "STOK HARIAN", startCol: 38, numCols: STOK_HEADERS.length, headers: STOK_HEADERS, sepColAfter: 0, bannerBg: "#18181B", headerBg: "#27272A", borderColor: "#3F3F46" }
};
const ARCHIVE_TOTAL_COLS = 38 + STOK_HEADERS.length - 1; // 42 kolom (A..AP)

function getDataVersion() {
    try {
        const props = PropertiesService.getScriptProperties();
        let v = props.getProperty("DATA_VERSION");
        if (!v) {
            v = String(Date.now());
            props.setProperty("DATA_VERSION", v);
        }
        return v;
    } catch (e) {
        return "0";
    }
}

function bumpDataVersion() {
    const v = String(Date.now());
    try {
        PropertiesService.getScriptProperties().setProperty("DATA_VERSION", v);
    } catch (e) { }
    return v;
}

function getChunkedCache(key) {
    try {
        const cache = CacheService.getScriptCache();
        if (!cache) return null;
        const metaRaw = cache.get(key + "_meta");
        if (!metaRaw) return null;
        const count = parseInt(metaRaw, 10);
        if (!count || count <= 0) return null;
        const chunkKeys = [];
        for (let i = 0; i < count; i++) chunkKeys.push(key + "_" + i);
        const chunks = cache.getAll(chunkKeys);
        let out = "";
        for (let i = 0; i < count; i++) {
            const part = chunks[chunkKeys[i]];
            if (part === undefined || part === null) return null;
            out += part;
        }
        return out;
    } catch (e) {
        return null;
    }
}

function putChunkedCache(key, str, ttlSec) {
    try {
        const cache = CacheService.getScriptCache();
        if (!cache || !str) return;
        const CHUNK_SIZE = 90000;
        const count = Math.ceil(str.length / CHUNK_SIZE);
        if (count > 20) return; // Batasi agar tidak membebani kuota CacheService
        const obj = {};
        obj[key + "_meta"] = String(count);
        for (let i = 0; i < count; i++) {
            obj[key + "_" + i] = str.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        }
        cache.putAll(obj, ttlSec || 300);
    } catch (e) { }
}

function getCurrentMonthWIB() {
    return Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM");
}

function getMonthRange(monthKey) {
    const m = String(monthKey || "").match(/^(\d{4})-(\d{2})$/);
    if (!m) return null;
    const y = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    const lastDay = new Date(y, mo, 0).getDate();
    return {
        from: m[1] + "-" + m[2] + "-01",
        to: m[1] + "-" + m[2] + "-" + String(lastDay).padStart(2, "0")
    };
}

function getArchiveTabName(monthKey) {
    const m = String(monthKey || "").match(/^(\d{4})-(\d{2})$/);
    if (!m) return "";
    const moIdx = parseInt(m[2], 10) - 1;
    if (moIdx < 0 || moIdx > 11) return "";
    return MONTH_NAMES_ID[moIdx] + " " + m[1];
}

function parseMonthFromArchiveTabName(tabName) {
    const s = String(tabName || "").trim();
    const m = s.match(/^([A-Za-z]+)\s+(\d{4})$/);
    if (!m) return "";
    const idx = MONTH_NAMES_ID.findIndex(function (nm) {
        return nm.toLowerCase() === m[1].toLowerCase();
    });
    if (idx < 0) return "";
    return m[2] + "-" + String(idx + 1).padStart(2, "0");
}

function isArchiveTabName(tabName) {
    return Boolean(parseMonthFromArchiveTabName(tabName));
}

function isMonthArchived(monthKey) {
    const mk = String(monthKey || "").slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(mk)) return false;
    return mk < getCurrentMonthWIB();
}

function listArchiveSheetsSorted() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const out = [];
    for (let i = 0; i < sheets.length; i++) {
        const name = sheets[i].getName();
        const mk = parseMonthFromArchiveTabName(name);
        if (mk) out.push({ monthKey: mk, name: name, sheet: sheets[i] });
    }
    out.sort(function (a, b) { return a.monthKey < b.monthKey ? -1 : (a.monthKey > b.monthKey ? 1 : 0); });
    return out;
}

function findArchiveSheet(monthKey) {
    const name = getArchiveTabName(monthKey);
    if (!name) return null;
    return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function formatArchiveHeaders(sheet, name) {
    const curMaxCols = sheet.getMaxColumns();
    if (curMaxCols < ARCHIVE_TOTAL_COLS) {
        sheet.insertColumnsAfter(curMaxCols, ARCHIVE_TOTAL_COLS - curMaxCols);
    }
    const blockList = [ARCHIVE_BLOCKS.log, ARCHIVE_BLOCKS.order, ARCHIVE_BLOCKS.sempol, ARCHIVE_BLOCKS.stok];
    for (let i = 0; i < blockList.length; i++) {
        const b = blockList[i];
        const banner = sheet.getRange(1, b.startCol, 1, b.numCols);
        try { banner.merge(); } catch (e) { }
        banner.setValue(b.title + " — " + name.toUpperCase())
            .setFontWeight("bold")
            .setFontSize(11)
            .setBackground(b.bannerBg)
            .setFontColor("#FFFFFF")
            .setHorizontalAlignment("center")
            .setVerticalAlignment("middle")
            .setBorder(true, true, true, true, true, true, b.borderColor, SpreadsheetApp.BorderStyle.SOLID);

        const hdr = sheet.getRange(2, b.startCol, 1, b.numCols);
        hdr.setValues([b.headers])
            .setFontWeight("bold")
            .setFontSize(10)
            .setBackground(b.headerBg)
            .setFontColor("#FFFFFF")
            .setHorizontalAlignment("center")
            .setVerticalAlignment("middle")
            .setWrap(true)
            .setBorder(true, true, true, true, true, true, b.borderColor, SpreadsheetApp.BorderStyle.SOLID);

        for (let c = 0; c < b.numCols; c++) {
            let w = 100;
            if (c === 0) w = 108;
            else if (c === 1) w = 86;
            else if (c === 2 && (b.key === "order" || b.key === "sempol")) w = 220;
            else if (c === 3 && b.key === "log") w = 210;
            else if (b.key === "stok") w = 130;
            sheet.setColumnWidth(b.startCol + c, w);
        }

        if (b.sepColAfter > 0) {
            sheet.setColumnWidth(b.sepColAfter, 28);
            sheet.getRange(1, b.sepColAfter, 2, 1).setBackground("#F4F4F5");
        }
    }
    sheet.setRowHeight(1, 30);
    sheet.setRowHeight(2, 36);
    sheet.setFrozenRows(2);
}

function getOrInitArchiveSheet(monthKey) {
    const name = getArchiveTabName(monthKey);
    if (!name) return null;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(name);
    if (sheet) return sheet;

    sheet = ss.insertSheet(name);
    formatArchiveHeaders(sheet, name);
    rapikanUrutanTab();
    return sheet;
}

function rapikanUrutanTab() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const desiredNames = ["Log_Transaksi", "Ayam", "Sempol", "Stok_Harian"];
    // Arsip urut dari bulan TERBARU ke terlama
    const archList = listArchiveSheetsSorted().reverse();
    for (let i = 0; i < archList.length; i++) {
        desiredNames.push(archList[i].name);
    }

    let pos = 1;
    for (let i = 0; i < desiredNames.length; i++) {
        const sh = ss.getSheetByName(desiredNames[i]);
        if (!sh) continue;
        try {
            ss.setActiveSheet(sh);
            ss.moveActiveSheet(pos);
        } catch (e) { }
        pos++;
    }
}

function rapikanTampilanArsip() {
    const archList = listArchiveSheetsSorted();
    for (let i = 0; i < archList.length; i++) {
        const sh = archList[i].sheet;
        const name = archList[i].name;
        const logs = archiveReadCleanLog(sh);
        const orders = archiveReadCleanOrder(sh);
        const sempol = archiveReadCleanSempol(sh);
        const stok = archiveReadCleanStok(sh);
        formatArchiveHeaders(sh, name);
        writeArchiveLogBlock(sh, logs);
        writeArchiveOrderBlock(sh, orders);
        writeArchiveSempolBlock(sh, sempol);
        writeArchiveStokBlock(sh, stok);
    }
    rapikanUrutanTab();
    SpreadsheetApp.flush();
    return { status: "FORMATTED", tabs: archList.map(function (a) { return a.name; }).reverse() };
}

function getArchiveBlockData(sheet, block) {
    if (!sheet) return { dispRows: [], notes: [], lastDataRow: ARCHIVE_DATA_START_ROW - 1 };
    const sheetLastRow = sheet.getLastRow();
    if (sheetLastRow < ARCHIVE_DATA_START_ROW) {
        return { dispRows: [], notes: [], lastDataRow: ARCHIVE_DATA_START_ROW - 1 };
    }
    const rowCount = sheetLastRow - ARCHIVE_DATA_START_ROW + 1;
    const dispRows = sheet.getRange(ARCHIVE_DATA_START_ROW, block.startCol, rowCount, block.numCols).getDisplayValues();
    const notes = block.key === "stok"
        ? []
        : sheet.getRange(ARCHIVE_DATA_START_ROW, block.startCol + 1, rowCount, 1).getNotes();

    let trimLen = dispRows.length;
    while (trimLen > 0) {
        const r = dispRows[trimLen - 1];
        const hasVal = r.some(function (cell) { return String(cell || "").trim() !== ""; });
        const hasNote = notes.length > 0 && String((notes[trimLen - 1] && notes[trimLen - 1][0]) || "").trim() !== "";
        if (hasVal || hasNote) break;
        trimLen--;
    }
    return {
        dispRows: dispRows.slice(0, trimLen),
        notes: notes.slice(0, trimLen),
        lastDataRow: ARCHIVE_DATA_START_ROW + trimLen - 1
    };
}

function clearArchiveBlockTail(sheet, block, newRowCount) {
    const sheetLastRow = sheet.getLastRow();
    const clearStart = ARCHIVE_DATA_START_ROW + newRowCount;
    if (sheetLastRow >= clearStart) {
        const clearCount = sheetLastRow - clearStart + 1;
        const tailRange = sheet.getRange(clearStart, block.startCol, clearCount, block.numCols);
        tailRange.clearContent();
        tailRange.clearFormat();
        tailRange.clearNote();
    }
}

function writeArchiveBlockValues(sheet, block, values, notesCol, bgColors, fontWeights, fontColors, hAligns, numFormats) {
    if (!sheet) return;
    const rowCount = values.length;
    if (rowCount > 0) {
        const maxRows = sheet.getMaxRows();
        const neededRows = ARCHIVE_DATA_START_ROW + rowCount - 1;
        if (maxRows < neededRows) {
            sheet.insertRowsAfter(maxRows, neededRows - maxRows);
        }
        const rng = sheet.getRange(ARCHIVE_DATA_START_ROW, block.startCol, rowCount, block.numCols);
        rng.setValues(values);
        if (bgColors && bgColors.length === rowCount) rng.setBackgrounds(bgColors);
        if (fontWeights && fontWeights.length === rowCount) rng.setFontWeights(fontWeights);
        if (fontColors && fontColors.length === rowCount) rng.setFontColors(fontColors);
        if (hAligns && hAligns.length === rowCount) rng.setHorizontalAlignments(hAligns);
        if (numFormats && numFormats.length === rowCount) rng.setNumberFormats(numFormats);
        rng.setVerticalAlignment("middle");
        rng.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);
        if (notesCol && notesCol.length === rowCount && block.key !== "stok") {
            sheet.getRange(ARCHIVE_DATA_START_ROW, block.startCol + 1, rowCount, 1).setNotes(notesCol);
        }
    }
    clearArchiveBlockTail(sheet, block, rowCount);
}

// ---------- Writer Terstruktur per Blok di Tab Arsip (Warna Sama Persis Tab Aktif) ----------
function writeArchiveLogBlock(sheet, cleanItems) {
    const b = ARCHIVE_BLOCKS.log;
    const sorted = cleanItems.slice().sort(function (a, bIt) {
        if (a.date !== bIt.date) return a.date < bIt.date ? -1 : 1;
        return String(a.time || "").localeCompare(String(bIt.time || ""));
    });
    const values = [], notes = [], bgs = [], fws = [], fcs = [], aligns = [], formats = [];
    const rowAlign = ["center", "center", "center", "left", "center", "right", "left", "right"];
    const rowFormat = ["@", "@", "@", "@", "@", "#,##0", "@", "#,##0"];

    const dateOrder = [], groupsMap = {};
    for (let i = 0; i < sorted.length; i++) {
        const it = sorted[i];
        const dKey = it.date || "";
        if (!groupsMap[dKey]) { groupsMap[dKey] = []; dateOrder.push(dKey); }
        groupsMap[dKey].push(it);
    }

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const grp = groupsMap[dKey];
        let totalKeluar = 0;
        for (let j = 0; j < grp.length; j++) {
            if (String(grp[j].type || "KELUAR").toUpperCase() === "KELUAR") {
                totalKeluar += Number(grp[j].amount) || 0;
            }
        }
        for (let j = 0; j < grp.length; j++) {
            const it = grp[j];
            const typeUp = String(it.type || "KELUAR").toUpperCase();
            values.push([
                "'" + dKey, "'" + (it.time || ""), typeUp,
                it.desc || "", it.weight || "", Number(it.amount) || 0,
                it.nota || "-", (j === 0 ? totalKeluar : "")
            ]);
            notes.push([it.id || ""]);
            bgs.push(["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", (j === 0 ? "#FEF3C7" : "#FFFFFF")]);
            fws.push(["normal", "normal", "normal", "normal", "normal", "normal", "normal", (j === 0 ? "bold" : "normal")]);
            fcs.push(["#18181B", "#18181B", "#18181B", "#18181B", "#18181B", "#18181B", "#18181B", (j === 0 ? "#78350F" : "#18181B")]);
            aligns.push(rowAlign);
            formats.push(rowFormat);
        }
        if (g < dateOrder.length - 1) {
            values.push(new Array(b.numCols).fill(""));
            notes.push([""]);
            bgs.push(new Array(b.numCols).fill("#FEE2E2"));
            fws.push(new Array(b.numCols).fill("normal"));
            fcs.push(new Array(b.numCols).fill("#18181B"));
            aligns.push(rowAlign);
            formats.push(new Array(b.numCols).fill("@"));
        }
    }
    writeArchiveBlockValues(sheet, b, values, notes, bgs, fws, fcs, aligns, formats);
}

function writeArchiveOrderBlock(sheet, cleanOrders) {
    const b = ARCHIVE_BLOCKS.order;
    const sorted = cleanOrders.slice().sort(function (a, bIt) {
        if (a.date !== bIt.date) return a.date < bIt.date ? -1 : 1;
        return String(a.time || "").localeCompare(String(bIt.time || ""));
    });
    const values = [], notes = [], bgs = [], fws = [], fcs = [], aligns = [], formats = [];
    const rowAlign = [
        "center", "center", "left",
        "center", "center", "center", "center",
        "center", "center", "center", "center",
        "center", "center", "center", "right", "right", "center"
    ];
    const rowFormat = [
        "@", "@", "@",
        "0", "0", "0", "0",
        "0", "0", "0", "0",
        "0", "0", "0", "#,##0", "#,##0", "@"
    ];

    const dateOrder = [], groupsMap = {};
    for (let i = 0; i < sorted.length; i++) {
        const o = sorted[i];
        const dKey = o.date || "";
        if (!groupsMap[dKey]) { groupsMap[dKey] = []; dateOrder.push(dKey); }
        groupsMap[dKey].push(o);
    }

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const grp = groupsMap[dKey];
        let totalPemasukanHarian = 0;
        for (let j = 0; j < grp.length; j++) {
            totalPemasukanHarian += Number(grp[j].totalPrice) || 0;
        }
        for (let j = 0; j < grp.length; j++) {
            const o = grp[j];
            const pay = normalizePaymentMethod(o.paymentMethod);
            const nums = [
                Number(o.nasi_krispy || 0), Number(o.nasi_bawang || 0),
                Number(o.ayam_krispy_aja_geprek || 0), Number(o.ayam_bawang_aja_geprek || 0),
                Number(o.ayam_krispy_aja_utuh || 0), Number(o.ayam_bawang_aja_utuh || 0),
                Number(o.menu_usus || 0), Number(o.menu_kulit || 0),
                Number(o.extra_sambel || 0), Number(o.nasi_putih || 0),
                Number(o.totalPorsi || 0)
            ];
            values.push([
                "'" + dKey, "'" + (o.time || ""), o.summary || "",
                nums[0], nums[1], nums[2], nums[3],
                nums[4], nums[5], nums[6], nums[7],
                nums[8], nums[9], nums[10], Number(o.totalPrice) || 0,
                (j === 0 ? totalPemasukanHarian : ""), pay
            ]);
            notes.push([o.id || ""]);

            const rowBg = new Array(b.numCols).fill("#FFFFFF");
            const rowFw = new Array(b.numCols).fill("normal");
            const rowFc = new Array(b.numCols).fill("#18181B");
            if (j === 0) {
                rowBg[15] = "#DCFCE7";
                rowFw[15] = "bold";
                rowFc[15] = "#14532D";
            }
            if (pay === "QRIS") {
                rowBg[16] = "#E0F2FE";
                rowFw[16] = "bold";
                rowFc[16] = "#0369A1";
            } else {
                rowFc[16] = "#71717A";
            }
            for (let c = 0; c < 11; c++) {
                if (nums[c] >= 1) {
                    rowBg[3 + c] = "#FEF08A";
                    rowFw[3 + c] = "bold";
                    rowFc[3 + c] = "#713F12";
                } else {
                    rowFc[3 + c] = "#71717A";
                }
            }
            bgs.push(rowBg);
            fws.push(rowFw);
            fcs.push(rowFc);
            aligns.push(rowAlign);
            formats.push(rowFormat);
        }
        if (g < dateOrder.length - 1) {
            values.push(new Array(b.numCols).fill(""));
            notes.push([""]);
            bgs.push(new Array(b.numCols).fill("#DCFCE7"));
            fws.push(new Array(b.numCols).fill("normal"));
            fcs.push(new Array(b.numCols).fill("#18181B"));
            aligns.push(rowAlign);
            formats.push(new Array(b.numCols).fill("@"));
        }
    }
    writeArchiveBlockValues(sheet, b, values, notes, bgs, fws, fcs, aligns, formats);
}

function writeArchiveSempolBlock(sheet, cleanSempol) {
    const b = ARCHIVE_BLOCKS.sempol;
    const sorted = cleanSempol.slice().sort(function (a, bIt) {
        if (a.date !== bIt.date) return a.date < bIt.date ? -1 : 1;
        return String(a.time || "").localeCompare(String(bIt.time || ""));
    });
    const values = [], notes = [], bgs = [], fws = [], fcs = [], aligns = [], formats = [];
    const rowAlign = ["center", "center", "left", "center", "right", "right", "center", "right", "center"];
    const rowFormat = ["@", "@", "@", "0", "#,##0", "#,##0", "0", "#,##0", "@"];

    const dateOrder = [], groupsMap = {};
    for (let i = 0; i < sorted.length; i++) {
        const s = sorted[i];
        const dKey = s.date || "";
        if (!groupsMap[dKey]) { groupsMap[dKey] = []; dateOrder.push(dKey); }
        groupsMap[dKey].push(s);
    }

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const grp = groupsMap[dKey];
        let dailyQty = 0, dailyRp = 0;
        for (let j = 0; j < grp.length; j++) {
            dailyQty += Number(grp[j].qty || grp[j].totalSempol || 0);
            dailyRp += Number(grp[j].totalPrice) || ((Number(grp[j].qty || 0)) * SEMPOL_PRICE);
        }
        for (let j = 0; j < grp.length; j++) {
            const s = grp[j];
            const pay = normalizePaymentMethod(s.paymentMethod);
            const qty = Number(s.qty || s.totalSempol || 0);
            const price = Number(s.totalPrice) || (qty * SEMPOL_PRICE);
            values.push([
                "'" + dKey, "'" + (s.time || ""), s.summary || (qty + "x Sempol"),
                qty, SEMPOL_PRICE, price,
                (j === 0 ? dailyQty : ""), (j === 0 ? dailyRp : ""), pay
            ]);
            notes.push([s.id || ""]);

            const rowBg = new Array(b.numCols).fill("#FFFFFF");
            const rowFw = new Array(b.numCols).fill("normal");
            const rowFc = new Array(b.numCols).fill("#18181B");
            if (qty >= 1) {
                rowBg[3] = "#FEF08A";
                rowFw[3] = "bold";
                rowFc[3] = "#713F12";
            }
            if (j === 0) {
                rowBg[6] = "#FFEDD5";
                rowFw[6] = "bold";
                rowFc[6] = "#9A3412";
                rowBg[7] = "#DCFCE7";
                rowFw[7] = "bold";
                rowFc[7] = "#14532D";
            }
            if (pay === "QRIS") {
                rowBg[8] = "#E0F2FE";
                rowFw[8] = "bold";
                rowFc[8] = "#0369A1";
            } else {
                rowFc[8] = "#71717A";
            }
            bgs.push(rowBg);
            fws.push(rowFw);
            fcs.push(rowFc);
            aligns.push(rowAlign);
            formats.push(rowFormat);
        }
        if (g < dateOrder.length - 1) {
            values.push(new Array(b.numCols).fill(""));
            notes.push([""]);
            bgs.push(new Array(b.numCols).fill("#DCFCE7"));
            fws.push(new Array(b.numCols).fill("normal"));
            fcs.push(new Array(b.numCols).fill("#18181B"));
            aligns.push(rowAlign);
            formats.push(new Array(b.numCols).fill("@"));
        }
    }
    writeArchiveBlockValues(sheet, b, values, notes, bgs, fws, fcs, aligns, formats);
}

function writeArchiveStokBlock(sheet, stokMap) {
    const b = ARCHIVE_BLOCKS.stok;
    const dates = Object.keys(stokMap || {}).sort();
    const values = [], bgs = [], fws = [], fcs = [], aligns = [], formats = [];
    const rowAlign = ["center", "center", "center", "center", "center"];
    const rowFormat = ["@", "0", "0", "0", "@"];
    for (let i = 0; i < dates.length; i++) {
        const d = dates[i];
        const e = stokMap[d];
        if (!e) continue;
        if (e.ayamKrispy === null && e.ayamBawang === null && e.sempol === null) continue;
        values.push([
            "'" + d,
            e.ayamKrispy === null ? "" : e.ayamKrispy,
            e.ayamBawang === null ? "" : e.ayamBawang,
            e.sempol === null ? "" : e.sempol,
            "'" + (e.updatedAt || "")
        ]);
        bgs.push(new Array(b.numCols).fill("#FFFFFF"));
        fws.push(new Array(b.numCols).fill("normal"));
        fcs.push(new Array(b.numCols).fill("#18181B"));
        aligns.push(rowAlign);
        formats.push(rowFormat);
    }
    writeArchiveBlockValues(sheet, b, values, null, bgs, fws, fcs, aligns, formats);
}

// ---------- Parser Blok Generik (Dipakai doGet, Arsip & Hybrid Write) ----------
function parseLogRows(dispRows, notes, dateCache, filterFrom, filterTo) {
    const out = [];
    for (let i = 0; i < dispRows.length; i++) {
        if (isLogSummaryRow(null, dispRows[i])) continue;
        const dateStr = normalizeDateStrCached(dispRows[i][0], dateCache);
        const descStr = String(dispRows[i][3] || "").trim();
        if (!dateStr && !descStr) continue;
        if (filterFrom && dateStr && dateStr < filterFrom) continue;
        if (filterTo && dateStr && dateStr > filterTo) continue;
        out.push({
            id: (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "",
            date: dateStr,
            time: String(dispRows[i][1] || "").replace(/^'+/, "").trim(),
            type: String(dispRows[i][2] || "KELUAR").trim().toUpperCase(),
            desc: descStr,
            weight: String(dispRows[i][4] || "").trim(),
            amount: Number(String(dispRows[i][5] || "").replace(/\D/g, "")) || 0,
            nota: String(dispRows[i][6] || "-")
        });
    }
    return out;
}

function getOrderColumnIndexes(headerVals) {
    let idxNk = -1, idxNb = -1, idxAkg = -1, idxAbg = -1, idxAku = -1, idxAbu = -1;
    let idxUss = -1, idxKlt = -1, idxSmb = -1, idxNsp = -1, porsiIdx = -1, priceIdx = -1, payIdx = -1;
    for (let c = 0; c < headerVals.length; c++) {
        const h = String(headerVals[c] || "").trim().toLowerCase();
        if (!h) continue;
        if (h.includes("metode") || h.includes("pembayaran") || h.includes("qris")) payIdx = c;
        else if (h.includes("nasi") && h.includes("krispy")) idxNk = c;
        else if (h.includes("nasi") && h.includes("bawang")) idxNb = c;
        else if (h.includes("nasi putih") || h === "+ nasi" || h === "nasi" || h === "+ nasi putih") idxNsp = c;
        else if (!h.includes("nasi")) {
            if (h.includes("krispy") && h.includes("geprek")) idxAkg = c;
            else if (h.includes("bawang") && h.includes("geprek")) idxAbg = c;
            else if (h.includes("krispy") && h.includes("utuh")) idxAku = c;
            else if (h.includes("bawang") && h.includes("utuh")) idxAbu = c;
            else if (h.includes("usus")) idxUss = c;
            else if (h.includes("kulit")) idxKlt = c;
            else if (h.includes("sambel") || h.includes("sambal")) idxSmb = c;
            else if (h.includes("total bayar") || h.includes("total harga") || h.includes("total nominal") || (h.includes("bayar") && !h.includes("harian"))) priceIdx = c;
            else if (h.includes("total porsi") || h.includes("jumlah porsi") || (h.includes("porsi") && !h.includes("nasi"))) porsiIdx = c;
        }
    }
    if (idxNk === -1) idxNk = 3;
    if (idxNb === -1) idxNb = 4;
    if (idxAkg === -1) idxAkg = 5;
    if (idxAbg === -1) idxAbg = 6;
    if (idxAku === -1) idxAku = 7;
    if (idxAbu === -1) idxAbu = 8;
    if (idxSmb === -1) idxSmb = idxUss >= 0 ? 11 : 9;
    if (idxNsp === -1) idxNsp = idxUss >= 0 ? 12 : 10;
    if (porsiIdx === -1) porsiIdx = idxUss >= 0 ? 13 : 11;
    if (priceIdx === -1) priceIdx = idxUss >= 0 ? 14 : 12;
    return { idxNk, idxNb, idxAkg, idxAbg, idxAku, idxAbu, idxUss, idxKlt, idxSmb, idxNsp, porsiIdx, priceIdx, payIdx };
}

function parseOrderRows(dispOrders, orderNotes, colIdx, dateCache, filterFrom, filterTo) {
    const out = [];
    for (let j = 0; j < dispOrders.length; j++) {
        if (isOrderSummaryRow(null, dispOrders[j])) continue;
        const oDate = normalizeDateStrCached(dispOrders[j][0], dateCache);
        const oSummary = String(dispOrders[j][2] || "").trim();
        if (!oDate || !oSummary) continue;
        if (filterFrom && oDate < filterFrom) continue;
        if (filterTo && oDate > filterTo) continue;

        let price = Number(String(dispOrders[j][colIdx.priceIdx] || "").replace(/\D/g, "")) || 0;
        let porsi = Number(String(dispOrders[j][colIdx.porsiIdx] || "").replace(/\D/g, "")) || 0;
        if (price === 0 && porsi > 1000) {
            price = porsi;
            porsi = 1;
        }
        let valUss = colIdx.idxUss >= 0 ? (Number(String(dispOrders[j][colIdx.idxUss] || "").replace(/\D/g, "")) || 0) : 0;
        let valKlt = colIdx.idxKlt >= 0 ? (Number(String(dispOrders[j][colIdx.idxKlt] || "").replace(/\D/g, "")) || 0) : 0;
        if (colIdx.idxUss === -1 && oSummary) {
            const mUss = oSummary.match(/\b(\d+)\s*x\s*\+?\s*usus\b/i);
            if (mUss) valUss = parseInt(mUss[1], 10) || 0;
        }
        if (colIdx.idxKlt === -1 && oSummary) {
            const mKlt = oSummary.match(/\b(\d+)\s*x\s*\+?\s*kulit\b/i);
            if (mKlt) valKlt = parseInt(mKlt[1], 10) || 0;
        }
        out.push({
            id: (orderNotes[j] && orderNotes[j][0]) ? String(orderNotes[j][0]).trim() : "",
            date: oDate,
            time: String(dispOrders[j][1] || "").replace(/^'+/, "").trim(),
            summary: oSummary,
            nasi_krispy: Number(String(dispOrders[j][colIdx.idxNk] || "").replace(/\D/g, "")) || 0,
            nasi_bawang: Number(String(dispOrders[j][colIdx.idxNb] || "").replace(/\D/g, "")) || 0,
            ayam_krispy_aja_geprek: Number(String(dispOrders[j][colIdx.idxAkg] || "").replace(/\D/g, "")) || 0,
            ayam_bawang_aja_geprek: Number(String(dispOrders[j][colIdx.idxAbg] || "").replace(/\D/g, "")) || 0,
            ayam_krispy_aja_utuh: Number(String(dispOrders[j][colIdx.idxAku] || "").replace(/\D/g, "")) || 0,
            ayam_bawang_aja_utuh: Number(String(dispOrders[j][colIdx.idxAbu] || "").replace(/\D/g, "")) || 0,
            menu_usus: valUss,
            menu_kulit: valKlt,
            extra_sambel: Number(String(dispOrders[j][colIdx.idxSmb] || "").replace(/\D/g, "")) || 0,
            nasi_putih: Number(String(dispOrders[j][colIdx.idxNsp] || "").replace(/\D/g, "")) || 0,
            totalPorsi: porsi,
            totalPrice: price,
            paymentMethod: colIdx.payIdx >= 0 ? normalizePaymentMethod(dispOrders[j][colIdx.payIdx]) : "TUNAI"
        });
    }
    return out;
}

function parseSempolRows(dispSempol, sempolNotes, sempolPayIdx, dateCache, filterFrom, filterTo) {
    const out = [];
    for (let k = 0; k < dispSempol.length; k++) {
        if (isSempolSummaryRow(null, dispSempol[k])) continue;
        const sDate = normalizeDateStrCached(dispSempol[k][0], dateCache);
        let sSummary = String(dispSempol[k][2] || "").trim();
        let qty = Number(String(dispSempol[k][3] || "").replace(/\D/g, "")) || 0;
        let totalPrice = Number(String(dispSempol[k][5] || "").replace(/\D/g, "")) || 0;
        if (!sDate && !sSummary && qty === 0) continue;
        if (qty === 0 && sSummary) {
            const m = sSummary.match(/(\d+)\s*x/i);
            if (m) qty = parseInt(m[1], 10) || 0;
        }
        if (qty === 0 && totalPrice >= SEMPOL_PRICE) qty = Math.round(totalPrice / SEMPOL_PRICE);
        if (totalPrice === 0 && qty > 0) totalPrice = qty * SEMPOL_PRICE;
        if (!sSummary && qty > 0) sSummary = qty + "x Sempol";
        if (!sDate || qty <= 0) continue;
        if (filterFrom && sDate < filterFrom) continue;
        if (filterTo && sDate > filterTo) continue;
        out.push({
            id: (sempolNotes[k] && sempolNotes[k][0]) ? String(sempolNotes[k][0]).trim() : "",
            date: sDate,
            time: String(dispSempol[k][1] || "").replace(/^'+/, "").trim(),
            summary: sSummary,
            qty: qty,
            totalSempol: qty,
            pricePerItem: SEMPOL_PRICE,
            totalPrice: totalPrice,
            paymentMethod: sempolPayIdx >= 0 ? normalizePaymentMethod(dispSempol[k][sempolPayIdx]) : "TUNAI"
        });
    }
    return out;
}

function parseStokRowsIntoMap(dispRows, outMap, dateCache, filterFrom, filterTo) {
    for (let i = 0; i < dispRows.length; i++) {
        const dStr = normalizeDateStrCached(dispRows[i][0], dateCache);
        if (!dStr) continue;
        if (filterFrom && dStr < filterFrom) continue;
        if (filterTo && dStr > filterTo) continue;
        const ayamKrispy = parseNullableStockVal(dispRows[i][1]);
        const ayamBawang = parseNullableStockVal(dispRows[i][2]);
        const sempol = parseNullableStockVal(dispRows[i][3]);
        if (ayamKrispy === null && ayamBawang === null && sempol === null) continue;
        outMap[dStr] = {
            ayamKrispy: ayamKrispy,
            ayamBawang: ayamBawang,
            sempol: sempol,
            updatedAt: String(dispRows[i][4] || "").replace(/^'+/, "").trim()
        };
    }
}

// ---------- Operasi Hybrid pada Tab Arsip ----------
function archiveReadCleanLog(sheet) {
    const d = getArchiveBlockData(sheet, ARCHIVE_BLOCKS.log);
    return parseLogRows(d.dispRows, d.notes, {}, "", "");
}
function archiveReadCleanOrder(sheet) {
    const d = getArchiveBlockData(sheet, ARCHIVE_BLOCKS.order);
    return parseOrderRows(d.dispRows, d.notes, getOrderColumnIndexes(ORDER_HEADERS), {}, "", "");
}
function archiveReadCleanSempol(sheet) {
    const d = getArchiveBlockData(sheet, ARCHIVE_BLOCKS.sempol);
    return parseSempolRows(d.dispRows, d.notes, SEMPOL_HEADERS.length - 1, {}, "", "");
}
function archiveReadCleanStok(sheet) {
    const d = getArchiveBlockData(sheet, ARCHIVE_BLOCKS.stok);
    const m = {};
    parseStokRowsIntoMap(d.dispRows, m, {}, "", "");
    return m;
}

function archiveUpsertStok(monthKey, target) {
    const sheet = getOrInitArchiveSheet(monthKey);
    const stokMap = archiveReadCleanStok(sheet);
    const dateStr = normalizeDateStr(target.date);
    const cur = stokMap[dateStr] || { ayamKrispy: null, ayamBawang: null, sempol: null };
    const nextKrispy = Object.prototype.hasOwnProperty.call(target, "ayamKrispy") ? parseNullableStockVal(target.ayamKrispy) : cur.ayamKrispy;
    const nextBawang = Object.prototype.hasOwnProperty.call(target, "ayamBawang") ? parseNullableStockVal(target.ayamBawang) : cur.ayamBawang;
    const nextSempol = Object.prototype.hasOwnProperty.call(target, "sempol") ? parseNullableStockVal(target.sempol) : cur.sempol;
    const updatedAt = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm");
    if (nextKrispy === null && nextBawang === null && nextSempol === null) {
        delete stokMap[dateStr];
    } else {
        stokMap[dateStr] = { ayamKrispy: nextKrispy, ayamBawang: nextBawang, sempol: nextSempol, updatedAt: updatedAt };
    }
    writeArchiveStokBlock(sheet, stokMap);
    SpreadsheetApp.flush();
    return { status: "STOK_SAVED", date: dateStr, ayamKrispy: nextKrispy, ayamBawang: nextBawang, sempol: nextSempol, updatedAt: updatedAt };
}

function archiveDeleteLogInSheet(sheet, target) {
    if (!sheet) return { status: "NOT_FOUND" };
    const items = archiveReadCleanLog(sheet);
    const targetId = String(target.id || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").trim();
    const targetDesc = String(target.desc || "").trim().toLowerCase();
    const targetAmt = Number(String(target.amount || "").replace(/\D/g, "")) || 0;
    let idx = -1;
    if (targetId) {
        idx = items.findIndex(function (x) { return x.id && x.id === targetId; });
    } else {
        for (let i = items.length - 1; i >= 0; i--) {
            const x = items[i];
            if (x.desc.toLowerCase() === targetDesc && x.amount === targetAmt && (!targetDate || x.date === targetDate) && (!targetTime || !x.time || x.time === targetTime)) {
                idx = i;
                break;
            }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    items.splice(idx, 1);
    writeArchiveLogBlock(sheet, items);
    SpreadsheetApp.flush();
    return { status: "DELETED" };
}

function archiveUpdateLogInSheet(sheet, oldIt, newIt) {
    if (!sheet) return { status: "NOT_FOUND" };
    const items = archiveReadCleanLog(sheet);
    const targetId = String(oldIt.id || newIt.id || "").trim();
    const oldDate = normalizeDateStr(oldIt.date);
    const oldTime = String(oldIt.time || "").replace(/^'+/, "").trim();
    const oldDesc = String(oldIt.desc || "").trim().toLowerCase();
    const oldAmt = Number(String(oldIt.amount || "").replace(/\D/g, "")) || 0;
    let idx = -1;
    if (targetId) {
        idx = items.findIndex(function (x) { return x.id && x.id === targetId; });
    } else {
        for (let i = items.length - 1; i >= 0; i--) {
            const x = items[i];
            if (x.desc.toLowerCase() === oldDesc && x.amount === oldAmt && (!oldDate || x.date === oldDate) && (!oldTime || !x.time || x.time === oldTime)) {
                idx = i;
                break;
            }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    if (newIt.type) items[idx].type = String(newIt.type).trim().toUpperCase();
    items[idx].desc = sanitizeSpreadsheetText(newIt.desc);
    items[idx].weight = sanitizeSpreadsheetText(newIt.weight || "");
    items[idx].amount = Number(newIt.amount) || 0;
    writeArchiveLogBlock(sheet, items);
    SpreadsheetApp.flush();
    return { status: "UPDATED" };
}

function archiveDeleteOrderInSheet(sheet, target) {
    if (!sheet) return { status: "NOT_FOUND" };
    const orders = archiveReadCleanOrder(sheet);
    const targetId = String(target.id || target.orderId || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetSummary = String(target.summary || "").trim().toLowerCase();
    const targetPrice = Number(target.totalPrice || 0);
    let idx = -1;
    if (targetId) idx = orders.findIndex(function (x) { return x.id && x.id === targetId; });
    if (idx < 0) {
        for (let i = orders.length - 1; i >= 0; i--) {
            const o = orders[i];
            const dateMatch = (!targetDate || o.date === targetDate);
            const timeMatch = (!targetTime || !o.time || o.time === targetTime || o.time.slice(0, 5) === targetTime.slice(0, 5));
            const priceMatch = (targetPrice === 0 || o.totalPrice === targetPrice);
            const sumMatch = (!targetSummary || o.summary.toLowerCase() === targetSummary);
            if (dateMatch && timeMatch && (priceMatch || sumMatch)) { idx = i; break; }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    orders.splice(idx, 1);
    writeArchiveOrderBlock(sheet, orders);
    SpreadsheetApp.flush();
    return { status: "DELETED", id: targetId };
}

function archiveUpdateOrderPaymentInSheet(sheet, target) {
    if (!sheet) return { status: "NOT_FOUND" };
    const orders = archiveReadCleanOrder(sheet);
    const targetId = String(target.id || target.orderId || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetSummary = String(target.summary || "").trim().toLowerCase();
    const targetPrice = Number(target.totalPrice || 0);
    let idx = -1;
    if (targetId) idx = orders.findIndex(function (x) { return x.id && x.id === targetId; });
    if (idx < 0) {
        for (let i = orders.length - 1; i >= 0; i--) {
            const o = orders[i];
            const dateMatch = (!targetDate || o.date === targetDate);
            const timeMatch = (!targetTime || !o.time || o.time === targetTime || o.time.slice(0, 5) === targetTime.slice(0, 5));
            const priceMatch = (targetPrice === 0 || o.totalPrice === targetPrice);
            const sumMatch = (!targetSummary || o.summary.toLowerCase() === targetSummary);
            if (dateMatch && timeMatch && (priceMatch || sumMatch)) { idx = i; break; }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    const nextMethod = normalizePaymentMethod(target.paymentMethod || target.metodeBayar);
    orders[idx].paymentMethod = nextMethod;
    writeArchiveOrderBlock(sheet, orders);
    SpreadsheetApp.flush();
    return { status: "UPDATED", id: targetId, paymentMethod: nextMethod };
}

function archiveDeleteSempolInSheet(sheet, target) {
    if (!sheet) return { status: "NOT_FOUND" };
    const list = archiveReadCleanSempol(sheet);
    const targetId = String(target.id || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetQty = Number(target.qty || target.totalSempol || 0);
    let idx = -1;
    if (targetId) idx = list.findIndex(function (x) { return x.id && x.id === targetId; });
    if (idx < 0) {
        for (let i = list.length - 1; i >= 0; i--) {
            const s = list[i];
            const dateMatch = (!targetDate || s.date === targetDate);
            const timeMatch = (!targetTime || !s.time || s.time === targetTime || s.time.slice(0, 5) === targetTime.slice(0, 5));
            if (dateMatch && timeMatch && (targetQty === 0 || s.qty === targetQty)) { idx = i; break; }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    list.splice(idx, 1);
    writeArchiveSempolBlock(sheet, list);
    SpreadsheetApp.flush();
    return { status: "DELETED", id: targetId };
}

function archiveUpdateSempolPaymentInSheet(sheet, target) {
    if (!sheet) return { status: "NOT_FOUND" };
    const list = archiveReadCleanSempol(sheet);
    const targetId = String(target.id || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetQty = Number(target.qty || target.totalSempol || 0);
    let idx = -1;
    if (targetId) idx = list.findIndex(function (x) { return x.id && x.id === targetId; });
    if (idx < 0) {
        for (let i = list.length - 1; i >= 0; i--) {
            const s = list[i];
            const dateMatch = (!targetDate || s.date === targetDate);
            const timeMatch = (!targetTime || !s.time || s.time === targetTime || s.time.slice(0, 5) === targetTime.slice(0, 5));
            if (dateMatch && timeMatch && (targetQty === 0 || s.qty === targetQty)) { idx = i; break; }
        }
    }
    if (idx < 0) return { status: "NOT_FOUND" };
    const nextMethod = normalizePaymentMethod(target.paymentMethod || target.metodeBayar);
    list[idx].paymentMethod = nextMethod;
    writeArchiveSempolBlock(sheet, list);
    SpreadsheetApp.flush();
    return { status: "UPDATED", id: targetId, paymentMethod: nextMethod };
}

function archiveSaveOrder(monthKey, ord) {
    const sheet = getOrInitArchiveSheet(monthKey);
    const orders = archiveReadCleanOrder(sheet);
    const orderId = String(ord.id || ord.orderId || "").trim();
    if (orderId && orders.some(function (x) { return x.id === orderId; })) {
        return { status: "ALREADY_SAVED", id: orderId };
    }
    const oDate = normalizeDateStr(ord.date);
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");
    const nk = Number(ord.nasi_krispy || 0), nb = Number(ord.nasi_bawang || 0);
    const akg = Number(ord.ayam_krispy_aja_geprek || 0), abg = Number(ord.ayam_bawang_aja_geprek || 0);
    const aku = Number(ord.ayam_krispy_aja_utuh || 0), abu = Number(ord.ayam_bawang_aja_utuh || 0);
    orders.push({
        id: orderId,
        date: oDate,
        time: String(ord.time || wibNowTime).replace(/^'+/, "").trim(),
        summary: sanitizeSpreadsheetText(ord.summary || ""),
        nasi_krispy: nk, nasi_bawang: nb,
        ayam_krispy_aja_geprek: akg, ayam_bawang_aja_geprek: abg,
        ayam_krispy_aja_utuh: aku, ayam_bawang_aja_utuh: abu,
        menu_usus: Number(ord.menu_usus || 0), menu_kulit: Number(ord.menu_kulit || 0),
        extra_sambel: Number(ord.extra_sambel || 0), nasi_putih: Number(ord.nasi_putih || 0),
        totalPorsi: Number(ord.totalPorsi || 0) || (nk + nb + akg + abg + aku + abu),
        totalPrice: Number(ord.totalPrice || 0),
        paymentMethod: normalizePaymentMethod(ord.paymentMethod || ord.metodeBayar)
    });
    writeArchiveOrderBlock(sheet, orders);
    SpreadsheetApp.flush();
    return { status: "ORDER_SAVED", id: orderId, archived: true };
}

function archiveSaveSempol(monthKey, rec) {
    const sheet = getOrInitArchiveSheet(monthKey);
    const list = archiveReadCleanSempol(sheet);
    const sempolId = String(rec.id || rec.sempolId || "").trim();
    if (sempolId && list.some(function (x) { return x.id === sempolId; })) {
        return { status: "ALREADY_SAVED", id: sempolId };
    }
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");
    let qty = Number(rec.qty || rec.totalSempol || rec.jumlah || 0);
    let totalPrice = Number(rec.totalPrice || rec.total || rec.amount || 0);
    if (qty === 0 && totalPrice >= SEMPOL_PRICE) qty = Math.round(totalPrice / SEMPOL_PRICE);
    if (totalPrice === 0 && qty > 0) totalPrice = qty * SEMPOL_PRICE;
    list.push({
        id: sempolId,
        date: normalizeDateStr(rec.date),
        time: String(rec.time || wibNowTime).replace(/^'+/, "").trim(),
        summary: sanitizeSpreadsheetText(rec.summary || (qty + "x Sempol")),
        qty: qty, totalSempol: qty,
        pricePerItem: SEMPOL_PRICE, totalPrice: totalPrice,
        paymentMethod: normalizePaymentMethod(rec.paymentMethod || rec.metodeBayar)
    });
    writeArchiveSempolBlock(sheet, list);
    SpreadsheetApp.flush();
    return { status: "SEMPOL_SAVED", id: sempolId, archived: true };
}

function archiveSaveLogItems(monthKey, items, driveUrl) {
    const sheet = getOrInitArchiveSheet(monthKey);
    const existing = archiveReadCleanLog(sheet);
    const existingIds = new Set(existing.map(function (x) { return x.id; }).filter(Boolean));
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");
    let added = 0;
    for (let i = 0; i < items.length; i++) {
        const it = items[i];
        const tid = String(it.id || "").trim();
        if (tid && existingIds.has(tid)) continue;
        existing.push({
            id: tid,
            date: normalizeDateStr(it.date),
            time: String(it.time || wibNowTime).replace(/^'+/, "").trim(),
            type: String(it.type || "KELUAR").trim().toUpperCase(),
            desc: sanitizeSpreadsheetText(it.desc || ""),
            weight: sanitizeSpreadsheetText(it.weight || ""),
            amount: Number(it.amount) || 0,
            nota: driveUrl || it.nota || "-"
        });
        if (tid) existingIds.add(tid);
        added++;
    }
    if (added > 0) {
        writeArchiveLogBlock(sheet, existing);
        SpreadsheetApp.flush();
    }
    return added;
}

// ---------- Arsip Otomatis Bulanan (Tgl 1 Dini Hari + Menu Manual) ----------
function arsipkanBulanLama() {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
        return { status: "BUSY", message: "Proses lain sedang berjalan" };
    }
    try {
        const currentMonth = getCurrentMonthWIB();
        const dateCache = {};
        const logSheet = getOrInitSheet();
        const orderSheet = getOrInitOrderSheet();
        const sempolSheet = getOrInitSempolSheet();
        const stokSheet = getOrInitStokSheet();

        // Baca semua baris aktif (displayValues + notes saja)
        const activeLog = logSheet.getLastRow() > 1
            ? parseLogRows(
                logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 7).getDisplayValues(),
                logSheet.getRange(2, 2, logSheet.getLastRow() - 1, 1).getNotes(),
                dateCache, "", ""
            ) : [];

        const orderReadCols = Math.max(orderSheet.getLastColumn(), ORDER_HEADERS.length);
        const orderHeader = orderSheet.getRange(1, 1, 1, orderReadCols).getDisplayValues()[0];
        const activeOrders = orderSheet.getLastRow() > 1
            ? parseOrderRows(
                orderSheet.getRange(2, 1, orderSheet.getLastRow() - 1, orderReadCols).getDisplayValues(),
                orderSheet.getRange(2, 2, orderSheet.getLastRow() - 1, 1).getNotes(),
                getOrderColumnIndexes(orderHeader),
                dateCache, "", ""
            ) : [];

        const sempolReadCols = Math.max(sempolSheet.getLastColumn(), SEMPOL_HEADERS.length);
        const sempolHeader = sempolSheet.getRange(1, 1, 1, sempolReadCols).getDisplayValues()[0];
        let sempolPayIdx = -1;
        for (let c = 0; c < sempolHeader.length; c++) {
            const h = String(sempolHeader[c] || "").trim().toLowerCase();
            if (h.includes("metode") || h.includes("pembayaran") || h.includes("qris")) { sempolPayIdx = c; break; }
        }
        const activeSempol = sempolSheet.getLastRow() > 1
            ? parseSempolRows(
                sempolSheet.getRange(2, 1, sempolSheet.getLastRow() - 1, sempolReadCols).getDisplayValues(),
                sempolSheet.getRange(2, 2, sempolSheet.getLastRow() - 1, 1).getNotes(),
                sempolPayIdx,
                dateCache, "", ""
            ) : [];

        const activeStokMap = {};
        if (stokSheet.getLastRow() > 1) {
            parseStokRowsIntoMap(
                stokSheet.getRange(2, 1, stokSheet.getLastRow() - 1, STOK_HEADERS.length).getDisplayValues(),
                activeStokMap, dateCache, "", ""
            );
        }

        // Kelompokkan bulan < currentMonth
        const bucketMap = {};
        function ensureBucket(mk) {
            if (!bucketMap[mk]) bucketMap[mk] = { log: [], order: [], sempol: [], stok: {} };
            return bucketMap[mk];
        }
        const keepLog = [], keepOrders = [], keepSempol = [], keepStok = {};

        for (let i = 0; i < activeLog.length; i++) {
            const mk = String(activeLog[i].date || "").slice(0, 7);
            if (/^\d{4}-\d{2}$/.test(mk) && mk < currentMonth) ensureBucket(mk).log.push(activeLog[i]);
            else keepLog.push(activeLog[i]);
        }
        for (let i = 0; i < activeOrders.length; i++) {
            const mk = String(activeOrders[i].date || "").slice(0, 7);
            if (/^\d{4}-\d{2}$/.test(mk) && mk < currentMonth) ensureBucket(mk).order.push(activeOrders[i]);
            else keepOrders.push(activeOrders[i]);
        }
        for (let i = 0; i < activeSempol.length; i++) {
            const mk = String(activeSempol[i].date || "").slice(0, 7);
            if (/^\d{4}-\d{2}$/.test(mk) && mk < currentMonth) ensureBucket(mk).sempol.push(activeSempol[i]);
            else keepSempol.push(activeSempol[i]);
        }
        Object.keys(activeStokMap).forEach(function (d) {
            const mk = d.slice(0, 7);
            if (/^\d{4}-\d{2}$/.test(mk) && mk < currentMonth) ensureBucket(mk).stok[d] = activeStokMap[d];
            else keepStok[d] = activeStokMap[d];
        });

        const oldMonths = Object.keys(bucketMap).sort();
        if (!oldMonths.length) {
            return { status: "NO_OLD_DATA", currentMonth: currentMonth, months: [] };
        }

        // Salin dulu + verifikasi jumlah baris di tab arsip
        const counts = {};
        for (let m = 0; m < oldMonths.length; m++) {
            const mk = oldMonths[m];
            const bk = bucketMap[mk];
            const archSheet = getOrInitArchiveSheet(mk);

            // Merge non-duplikat dengan data arsip yang mungkin sudah ada
            const mergedLog = archiveReadCleanLog(archSheet);
            const logIds = new Set(mergedLog.map(function (x) { return x.id; }).filter(Boolean));
            const logKeys = new Set(mergedLog.map(function (x) { return x.date + "|" + x.time + "|" + x.desc + "|" + x.amount; }));
            bk.log.forEach(function (x) {
                const k = x.date + "|" + x.time + "|" + x.desc + "|" + x.amount;
                if ((x.id && logIds.has(x.id)) || (!x.id && logKeys.has(k))) return;
                mergedLog.push(x);
                if (x.id) logIds.add(x.id);
                logKeys.add(k);
            });

            const mergedOrders = archiveReadCleanOrder(archSheet);
            const ordIds = new Set(mergedOrders.map(function (x) { return x.id; }).filter(Boolean));
            const ordKeys = new Set(mergedOrders.map(function (x) { return x.date + "|" + x.time + "|" + x.summary + "|" + x.totalPrice; }));
            bk.order.forEach(function (x) {
                const k = x.date + "|" + x.time + "|" + x.summary + "|" + x.totalPrice;
                if ((x.id && ordIds.has(x.id)) || (!x.id && ordKeys.has(k))) return;
                mergedOrders.push(x);
                if (x.id) ordIds.add(x.id);
                ordKeys.add(k);
            });

            const mergedSempol = archiveReadCleanSempol(archSheet);
            const smpIds = new Set(mergedSempol.map(function (x) { return x.id; }).filter(Boolean));
            const smpKeys = new Set(mergedSempol.map(function (x) { return x.date + "|" + x.time + "|" + x.qty + "|" + x.totalPrice; }));
            bk.sempol.forEach(function (x) {
                const k = x.date + "|" + x.time + "|" + x.qty + "|" + x.totalPrice;
                if ((x.id && smpIds.has(x.id)) || (!x.id && smpKeys.has(k))) return;
                mergedSempol.push(x);
                if (x.id) smpIds.add(x.id);
                smpKeys.add(k);
            });

            const mergedStok = archiveReadCleanStok(archSheet);
            Object.keys(bk.stok).forEach(function (d) { mergedStok[d] = bk.stok[d]; });

            writeArchiveLogBlock(archSheet, mergedLog);
            writeArchiveOrderBlock(archSheet, mergedOrders);
            writeArchiveSempolBlock(archSheet, mergedSempol);
            writeArchiveStokBlock(archSheet, mergedStok);
            SpreadsheetApp.flush();

            // Verifikasi jumlah baris arsip cocok sebelum hapus di sheet aktif
            if (archiveReadCleanLog(archSheet).length < mergedLog.length ||
                archiveReadCleanOrder(archSheet).length < mergedOrders.length ||
                archiveReadCleanSempol(archSheet).length < mergedSempol.length) {
                throw new Error("Verifikasi arsip bulan " + mk + " gagal; sheet aktif tidak diubah.");
            }
            counts[getArchiveTabName(mk)] = {
                log: bk.log.length,
                order: bk.order.length,
                sempol: bk.sempol.length,
                stok: Object.keys(bk.stok).length
            };
        }

        // Bersihkan sheet aktif & tulis ulang hanya bulan berjalan
        if (keepLog.length !== activeLog.length) {
            safeClearDataRows(logSheet, TABLE_HEADERS.length);
            if (keepLog.length > 0) {
                const rowsLog = keepLog.map(function (x) { return [x.date, x.time, x.type, x.desc, x.weight, x.amount, x.nota, ""]; });
                logSheet.getRange(2, 1, rowsLog.length, 1).setNumberFormat("@");
                logSheet.getRange(2, 2, rowsLog.length, 1).setNumberFormat("@");
                logSheet.getRange(2, 1, rowsLog.length, TABLE_HEADERS.length).setValues(rowsLog);
                logSheet.getRange(2, 2, rowsLog.length, 1).setNotes(keepLog.map(function (x) { return [x.id || ""]; }));
            }
            rapikanJedaHarianLog(logSheet);
        }

        if (keepOrders.length !== activeOrders.length) {
            safeClearDataRows(orderSheet, ORDER_HEADERS.length);
            if (keepOrders.length > 0) {
                const rowsOrd = keepOrders.map(function (o) {
                    return [
                        o.date, o.time, o.summary,
                        o.nasi_krispy, o.nasi_bawang, o.ayam_krispy_aja_geprek, o.ayam_bawang_aja_geprek,
                        o.ayam_krispy_aja_utuh, o.ayam_bawang_aja_utuh, o.menu_usus, o.menu_kulit,
                        o.extra_sambel, o.nasi_putih, o.totalPorsi, o.totalPrice, "", normalizePaymentMethod(o.paymentMethod)
                    ];
                });
                orderSheet.getRange(2, 1, rowsOrd.length, 1).setNumberFormat("@");
                orderSheet.getRange(2, 2, rowsOrd.length, 1).setNumberFormat("@");
                orderSheet.getRange(2, 1, rowsOrd.length, ORDER_HEADERS.length).setValues(rowsOrd);
                orderSheet.getRange(2, 2, rowsOrd.length, 1).setNotes(keepOrders.map(function (o) { return [o.id || ""]; }));
            }
            rapikanJedaHarianPesanan(orderSheet, true);
        }

        if (keepSempol.length !== activeSempol.length) {
            safeClearDataRows(sempolSheet, SEMPOL_HEADERS.length);
            if (keepSempol.length > 0) {
                const rowsSmp = keepSempol.map(function (s) {
                    return [s.date, s.time, s.summary, s.qty, SEMPOL_PRICE, s.totalPrice, "", "", normalizePaymentMethod(s.paymentMethod)];
                });
                sempolSheet.getRange(2, 1, rowsSmp.length, 1).setNumberFormat("@");
                sempolSheet.getRange(2, 2, rowsSmp.length, 1).setNumberFormat("@");
                sempolSheet.getRange(2, 1, rowsSmp.length, SEMPOL_HEADERS.length).setValues(rowsSmp);
                sempolSheet.getRange(2, 2, rowsSmp.length, 1).setNotes(keepSempol.map(function (s) { return [s.id || ""]; }));
            }
            rapikanJedaHarianSempol(sempolSheet, true);
        }

        const keepStokDates = Object.keys(keepStok).sort();
        if (keepStokDates.length !== Object.keys(activeStokMap).length) {
            safeClearDataRows(stokSheet, STOK_HEADERS.length);
            if (keepStokDates.length > 0) {
                const rowsStk = keepStokDates.map(function (d) {
                    const e = keepStok[d];
                    return [d, e.ayamKrispy === null ? "" : e.ayamKrispy, e.ayamBawang === null ? "" : e.ayamBawang, e.sempol === null ? "" : e.sempol, e.updatedAt || ""];
                });
                stokSheet.getRange(2, 1, rowsStk.length, 1).setNumberFormat("@");
                stokSheet.getRange(2, 5, rowsStk.length, 1).setNumberFormat("@");
                stokSheet.getRange(2, 1, rowsStk.length, STOK_HEADERS.length).setValues(rowsStk);
                stokSheet.getRange(2, 1, rowsStk.length, STOK_HEADERS.length).setHorizontalAlignment("center").setVerticalAlignment("middle");
            }
        }

        SpreadsheetApp.flush();
        rapikanUrutanTab();
        bumpDataVersion();
        return { status: "ARCHIVED", currentMonth: currentMonth, months: oldMonths, counts: counts };
    } finally {
        lock.releaseLock();
    }
}

function pasangTriggerArsipBulanan() {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
        if (triggers[i].getHandlerFunction() === "arsipkanBulanLama") {
            ScriptApp.deleteTrigger(triggers[i]);
        }
    }
    ScriptApp.newTrigger("arsipkanBulanLama")
        .timeBased()
        .onMonthDay(1)
        .atHour(2)
        .create();
    return { status: "TRIGGER_INSTALLED", schedule: "Setiap tanggal 1 pukul 02:00 WIB" };
}

function sanitizeSpreadsheetText(val) {
    if (val === null || val === undefined) return "";
    const str = String(val).trim();
    if (/^[=+\-@]/.test(str)) {
        return "'" + str;
    }
    return str;
}

function normalizePaymentMethod(val) {
    const s = String(val || "").trim().toUpperCase();
    return s === "QRIS" ? "QRIS" : "TUNAI";
}

function isLogSummaryRow(rawRow, dispRow) {
    const dateStr = String((dispRow && dispRow[0]) || (rawRow && rawRow[0]) || "").trim();
    const typeStr = String((dispRow && dispRow[2]) || (rawRow && rawRow[2]) || "").trim().toUpperCase();
    const descStr = String((dispRow && dispRow[3]) || (rawRow && rawRow[3]) || "").trim().toUpperCase();
    if (!dateStr) return true;
    if (typeStr === "REKAP") return true;
    if (descStr.indexOf("TOTAL PENGELUARAN") === 0) return true;
    return false;
}

function isOrderSummaryRow(rawRow, dispRow) {
    const dateStr = String((dispRow && dispRow[0]) || (rawRow && rawRow[0]) || "").trim();
    const summaryStr = String((dispRow && dispRow[2]) || (rawRow && rawRow[2]) || "").trim().toUpperCase();
    if (!dateStr) return true;
    if (summaryStr.indexOf("TOTAL PEMASUKAN") === 0) return true;
    return false;
}

function isSempolSummaryRow(rawRow, dispRow) {
    const dateStr = String((dispRow && dispRow[0]) || (rawRow && rawRow[0]) || "").trim();
    const summaryStr = String((dispRow && dispRow[2]) || (rawRow && rawRow[2]) || "").trim().toUpperCase();
    if (!dateStr) return true;
    if (summaryStr.indexOf("TOTAL") === 0) return true;
    return false;
}

// =======================================================
// 1. SHEET LOG_TRANSAKSI (KEUANGAN)
// =======================================================
function rapikanJedaHarianLog(sheet) {
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
        formatHeaderStyle(sheet, TABLE_HEADERS);
        return;
    }

    const readCols = Math.max(sheet.getLastColumn(), 8);
    const rawValues = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
    const dispValues = sheet.getRange(2, 1, lastRow - 1, readCols).getDisplayValues();

    const cleanItems = [];
    for (let i = 0; i < rawValues.length; i++) {
        if (isLogSummaryRow(rawValues[i], dispValues[i])) continue;
        const dateStr = normalizeDateStr(rawValues[i][0] || dispValues[i][0]);
        const descStr = String(dispValues[i][3] || "").trim();
        if (!dateStr && !descStr) continue;

        cleanItems.push({
            date: dateStr,
            time: String(dispValues[i][1] || "").replace(/^'+/, "").trim(),
            type: String(dispValues[i][2] || "KELUAR").trim().toUpperCase(),
            desc: descStr,
            weight: String(dispValues[i][4] || "").trim(),
            amount: Number(String(dispValues[i][5]).replace(/\D/g, "")) || 0,
            nota: String(dispValues[i][6] || "-").trim() || "-"
        });
    }

    formatHeaderStyle(sheet, TABLE_HEADERS);

    if (cleanItems.length === 0) {
        safeClearDataRows(sheet, 8);
        return;
    }

    const dateOrder = [];
    const groupsMap = {};
    for (let i = 0; i < cleanItems.length; i++) {
        const it = cleanItems[i];
        const dKey = it.date || Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
        if (!groupsMap[dKey]) {
            groupsMap[dKey] = [];
            dateOrder.push(dKey);
        }
        groupsMap[dKey].push(it);
    }

    const outRows = [];
    const bgRows = [];
    const fontWeights = [];
    const fontColors = [];
    const hAligns = [];
    const numFormats = [];

    const rowAlign = ["center", "center", "center", "left", "center", "right", "center", "right"];
    const rowFormat = ["@", "@", "@", "@", "@", "#,##0", "@", "#,##0"];

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const groupItems = groupsMap[dKey];
        let totalKeluar = 0;

        for (let j = 0; j < groupItems.length; j++) {
            const it = groupItems[j];
            if (it.type === "KELUAR") {
                totalKeluar += Number(it.amount) || 0;
            }
        }

        for (let j = 0; j < groupItems.length; j++) {
            const it = groupItems[j];
            const dailyTotalVal = (j === 0) ? totalKeluar : "";

            outRows.push([
                "'" + dKey,
                "'" + it.time,
                it.type,
                it.desc,
                it.weight,
                Number(it.amount) || 0,
                it.nota,
                dailyTotalVal
            ]);
            bgRows.push(["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", (j === 0 ? "#FEF3C7" : "#FFFFFF")]);
            fontWeights.push(["normal", "normal", "normal", "normal", "normal", "normal", "normal", (j === 0 ? "bold" : "normal")]);
            fontColors.push(["#18181B", "#18181B", "#18181B", "#18181B", "#18181B", "#18181B", "#18181B", (j === 0 ? "#78350F" : "#18181B")]);
            hAligns.push(rowAlign);
            numFormats.push(rowFormat);
        }

        if (g < dateOrder.length - 1) {
            outRows.push(new Array(8).fill(""));
            bgRows.push(new Array(8).fill("#FEE2E2"));
            fontWeights.push(new Array(8).fill("normal"));
            fontColors.push(new Array(8).fill("#18181B"));
            hAligns.push(rowAlign);
            numFormats.push(new Array(8).fill("@"));
        }
    }

    const targetLastRow = 1 + outRows.length;
    if (lastRow > targetLastRow) {
        try {
            sheet.deleteRows(targetLastRow + 1, lastRow - targetLastRow);
        } catch (e) {
            sheet.getRange(targetLastRow + 1, 1, lastRow - targetLastRow, 8).clearContent().clearFormat();
        }
    }

    const range = sheet.getRange(2, 1, outRows.length, 8);
    range.setValues(outRows);
    range.setBackgrounds(bgRows);
    range.setFontWeights(fontWeights);
    range.setFontColors(fontColors);
    range.setHorizontalAlignments(hAligns);
    range.setNumberFormats(numFormats);
    range.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);

    for (let r = 0; r < outRows.length; r++) {
        const isDivider = (!outRows[r][0] && !outRows[r][3]);
        sheet.setRowHeight(r + 2, isDivider ? 24 : 28);
    }
}

function simpanKeLogTransaksi(payload) {
    const sheet = getOrInitSheet();
    const items = payload.items || [];
    if (!items.length) {
        return { status: "OK", saved: 0 };
    }

    const lastRow = sheet.getLastRow();
    const cache = CacheService.getScriptCache();
    const existingTxIds = new Set();
    if (lastRow > 1) {
        const checkRows = Math.min(200, lastRow - 1);
        const prevNotes = sheet.getRange(lastRow - checkRows + 1, 2, checkRows, 1).getNotes();
        for (let r = 0; r < prevNotes.length; r++) {
            const nid = (prevNotes[r] && prevNotes[r][0]) ? String(prevNotes[r][0]).trim() : "";
            if (nid) existingTxIds.add(nid);
        }
    }

    const filteredItems = [];
    for (let i = 0; i < items.length; i++) {
        const it = items[i];
        const tid = String(it.id || "").trim();
        if (tid) {
            if (cache && cache.get("TRX_" + tid)) {
                continue;
            }
            if (existingTxIds.has(tid)) {
                if (cache) cache.put("TRX_" + tid, "1", 21600);
                continue;
            }
        }
        filteredItems.push(it);
    }

    if (!filteredItems.length) {
        return { status: "OK", saved: 0, message: "ALREADY_SAVED" };
    }

    let driveUrl = "-";
    if (payload.photoBase64 && payload.photoBase64.startsWith("data:image")) {
        const primaryTxId = filteredItems[0].id ? String(filteredItems[0].id).trim() : "";
        const photoCacheKey = primaryTxId ? ("DRIVE_PHOTO_" + primaryTxId) : null;
        const cachedUrl = (photoCacheKey && cache) ? cache.get(photoCacheKey) : null;
        if (cachedUrl) {
            driveUrl = cachedUrl;
        } else {
            try {
                driveUrl = savePhotoToDrive(payload.photoBase64);
                if (photoCacheKey && cache && driveUrl && driveUrl !== "-") {
                    cache.put(photoCacheKey, driveUrl, 21600);
                }
            } catch (e) {
                driveUrl = "-";
            }
        }
    }

    // Hybrid routing: pisahkan item bulan arsip (< bulan berjalan) vs bulan aktif
    const archivedGroups = {};
    const activeOnlyItems = [];
    const wibNowDateCheck = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    for (let i = 0; i < filteredItems.length; i++) {
        const dStr = normalizeDateStr(filteredItems[i].date) || wibNowDateCheck;
        const mk = dStr.slice(0, 7);
        if (isMonthArchived(mk)) {
            if (!archivedGroups[mk]) archivedGroups[mk] = [];
            archivedGroups[mk].push(filteredItems[i]);
        } else {
            activeOnlyItems.push(filteredItems[i]);
        }
    }
    let archivedSaved = 0;
    const archKeys = Object.keys(archivedGroups);
    for (let i = 0; i < archKeys.length; i++) {
        archivedSaved += archiveSaveLogItems(archKeys[i], archivedGroups[archKeys[i]], driveUrl);
    }
    if (!activeOnlyItems.length) {
        return { status: "OK", saved: archivedSaved, driveUrl: driveUrl, archived: true };
    }
    filteredItems.length = 0;
    for (let i = 0; i < activeOnlyItems.length; i++) filteredItems.push(activeOnlyItems[i]);

    const wibNowDate = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");

    let lastDate = "";
    let lastRowIsDivider = false;
    const firstRowByDate = {};
    const currentTotalByDate = {};

    if (lastRow > 1) {
        const readRows = Math.min(200, lastRow - 1);
        const startR = lastRow - readRows + 1;
        const dispData = sheet.getRange(startR, 1, readRows, 8).getDisplayValues();

        const bottomRow = dispData[dispData.length - 1];
        if (!bottomRow[0] && !bottomRow[3]) {
            lastRowIsDivider = true;
        }

        for (let k = dispData.length - 1; k >= 0; k--) {
            const rDate = normalizeDateStr(dispData[k][0]);
            if (rDate && !isLogSummaryRow([rDate], dispData[k])) {
                if (!lastDate) {
                    lastDate = rDate;
                }
                firstRowByDate[rDate] = startR + k;
                const totVal = Number(String(dispData[k][7] || "").replace(/\D/g, "")) || 0;
                if (totVal > 0 && !currentTotalByDate[rDate]) {
                    currentTotalByDate[rDate] = totVal;
                }
            }
        }
    }

    const addedKeluarByDate = {};
    let needsReorganize = false;
    for (let i = 0; i < filteredItems.length; i++) {
        const item = filteredItems[i];
        const itemDate = normalizeDateStr(item.date) || wibNowDate;
        const itemType = String(item.type || "KELUAR").toUpperCase();
        const itemAmt = Number(item.amount) || 0;
        if (itemType === "KELUAR") {
            addedKeluarByDate[itemDate] = (addedKeluarByDate[itemDate] || 0) + itemAmt;
        }
        if (lastDate && itemDate !== lastDate && (firstRowByDate[itemDate] || itemDate < lastDate)) {
            needsReorganize = true;
        }
    }

    const outRows = [];
    const notesCol = [];
    const bgRows = [];
    const fwRows = [];
    const fcRows = [];
    const rowHeights = [];

    const defaultAlign = ["center", "center", "center", "left", "center", "right", "center", "right"];
    const defaultFormat = ["@", "@", "@", "@", "@", "#,##0", "@", "#,##0"];
    const initializedNewDate = {};

    for (let i = 0; i < filteredItems.length; i++) {
        const item = filteredItems[i];
        const itemDate = normalizeDateStr(item.date) || wibNowDate;
        const itemTime = String(item.time || wibNowTime).replace(/^'+/, "").trim();
        const itemType = String(item.type || "KELUAR").toUpperCase();
        const itemDesc = sanitizeSpreadsheetText(item.desc);
        const itemWeight = sanitizeSpreadsheetText(item.weight);
        const itemAmt = Number(item.amount) || 0;
        const itemNota = (item.nota && driveUrl !== "-")
            ? driveUrl
            : (typeof item.nota === "string" && item.nota.startsWith("http") ? item.nota : "-");

        const isSameDay = (lastDate === itemDate);

        if (!isSameDay && lastRow + outRows.length > 1 && !lastRowIsDivider) {
            outRows.push(new Array(8).fill(""));
            notesCol.push([""]);
            bgRows.push(new Array(8).fill("#FEE2E2"));
            fwRows.push(new Array(8).fill("normal"));
            fcRows.push(new Array(8).fill("#18181B"));
            rowHeights.push(24);
            lastRowIsDivider = true;
        }

        const isFirstOfDate = (!firstRowByDate[itemDate] && !initializedNewDate[itemDate]);
        let dailyTotalVal = "";
        if (isFirstOfDate) {
            dailyTotalVal = addedKeluarByDate[itemDate] || 0;
            initializedNewDate[itemDate] = true;
        }

        outRows.push([
            "'" + itemDate,
            "'" + itemTime,
            itemType,
            itemDesc,
            itemWeight,
            itemAmt,
            itemNota,
            dailyTotalVal
        ]);
        notesCol.push([String(item.id || "").trim()]);
        lastRowIsDivider = false;

        const rBg = new Array(8).fill("#FFFFFF");
        const rFw = new Array(8).fill("normal");
        const rFc = new Array(8).fill("#18181B");

        if (isFirstOfDate) {
            rBg[7] = "#FEF3C7";
            rFw[7] = "bold";
            rFc[7] = "#78350F";
        }

        bgRows.push(rBg);
        fwRows.push(rFw);
        fcRows.push(rFc);
        rowHeights.push(28);

        lastDate = itemDate;
    }

    if (outRows.length === 0) {
        return { status: "OK", saved: 0 };
    }

    const insertStartRow = lastRow + 1;
    const insertRange = sheet.getRange(insertStartRow, 1, outRows.length, 8);

    insertRange.setValues(outRows);
    sheet.getRange(insertStartRow, 2, outRows.length, 1).setNotes(notesCol);
    insertRange.setBackgrounds(bgRows);
    insertRange.setFontWeights(fwRows);
    insertRange.setFontColors(fcRows);
    insertRange.setHorizontalAlignments(new Array(outRows.length).fill(defaultAlign));
    insertRange.setNumberFormats(new Array(outRows.length).fill(defaultFormat));
    insertRange.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);

    for (let h = 0; h < rowHeights.length; h++) {
        sheet.setRowHeight(insertStartRow + h, rowHeights[h]);
    }

    if (cache) {
        for (let i = 0; i < filteredItems.length; i++) {
            const tid = String(filteredItems[i].id || "").trim();
            if (tid) {
                cache.put("TRX_" + tid, "1", 21600);
            }
        }
    }

    if (needsReorganize) {
        rapikanJedaHarianLog(sheet);
    } else {
        for (const dKey in addedKeluarByDate) {
            if (firstRowByDate[dKey] && addedKeluarByDate[dKey] > 0) {
                const prevTot = currentTotalByDate[dKey] || 0;
                sheet.getRange(firstRowByDate[dKey], 8).setValue(prevTot + addedKeluarByDate[dKey]);
            }
        }
    }

    SpreadsheetApp.flush();
    return { status: "OK", saved: filteredItems.length };
}

// =======================================================
// 2. SHEET AYAM (MENU AYAM & EKSTRA)
// =======================================================
function formatSingleOrderRow(sheet, rowIdx, itemNums, isFirstRowOfDay, paymentMethod) {
    const rowRange = sheet.getRange(rowIdx, 1, 1, ORDER_HEADERS.length);
    const rowAlign = ["center", "center", "left", "center", "center", "center", "center", "center", "center", "center", "center", "center", "center", "center", "right", "right", "center"];
    const rowFormat = ["@", "@", "@", "0", "0", "0", "0", "0", "0", "0", "0", "0", "0", "0", "#,##0", "#,##0", "@"];
    const bgRow = new Array(ORDER_HEADERS.length).fill("#FFFFFF");
    const fwRow = new Array(ORDER_HEADERS.length).fill("normal");
    const fcRow = new Array(ORDER_HEADERS.length).fill("#18181B");

    if (isFirstRowOfDay) {
        bgRow[15] = "#DCFCE7";
        fwRow[15] = "bold";
        fcRow[15] = "#14532D";
    }

    if (normalizePaymentMethod(paymentMethod) === "QRIS") {
        bgRow[16] = "#E0F2FE";
        fwRow[16] = "bold";
        fcRow[16] = "#0369A1";
    } else {
        fcRow[16] = "#71717A";
    }

    for (let c = 0; c < itemNums.length; c++) {
        if (itemNums[c] >= 1) {
            bgRow[3 + c] = "#FEF08A";
            fwRow[3 + c] = "bold";
            fcRow[3 + c] = "#713F12";
        } else {
            fcRow[3 + c] = "#71717A";
        }
    }

    rowRange.setHorizontalAlignments([rowAlign]);
    rowRange.setNumberFormats([rowFormat]);
    rowRange.setBackgrounds([bgRow]);
    rowRange.setFontWeights([fwRow]);
    rowRange.setFontColors([fcRow]);
    rowRange.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(rowIdx, 28);
}

function rapikanJedaHarianPesanan(orderSheet, skipNotify) {
    const lastRow = orderSheet.getLastRow();
    const lastCol = orderSheet.getLastColumn();

    if (lastRow <= 1) {
        formatOrderHeaderStyle(orderSheet);
        return;
    }

    const maxReadCols = Math.max(lastCol, 18);
    const headerRow = orderSheet.getRange(1, 1, 1, maxReadCols).getDisplayValues()[0];

    const colsNasiKrispy = [];
    const colsNasiBawang = [];
    let idxAkg = -1;
    let idxAbg = -1;
    let idxAku = -1;
    let idxAbu = -1;
    let idxUss = -1;
    let idxKlt = -1;
    let idxSmb = -1;
    let idxNsp = -1;
    let idxTpr = -1;
    let idxTby = -1;
    let idxPay = -1;

    for (let c = 0; c < headerRow.length; c++) {
        const h = String(headerRow[c] || "").trim().toLowerCase();
        if (!h) continue;

        if (h.includes("metode") || h.includes("pembayaran") || h.includes("qris")) {
            idxPay = c;
        } else if (h.includes("nasi") && h.includes("krispy")) {
            colsNasiKrispy.push(c);
        } else if (h.includes("nasi") && h.includes("bawang")) {
            colsNasiBawang.push(c);
        } else if (h.includes("nasi putih") || h === "+ nasi" || h === "nasi" || h === "+ nasi putih") {
            idxNsp = c;
        } else if (!h.includes("nasi")) {
            if (h.includes("krispy") && h.includes("geprek")) {
                idxAkg = c;
            } else if (h.includes("bawang") && h.includes("geprek")) {
                idxAbg = c;
            } else if (h.includes("krispy") && h.includes("utuh")) {
                idxAku = c;
            } else if (h.includes("bawang") && h.includes("utuh")) {
                idxAbu = c;
            } else if (h.includes("usus")) {
                idxUss = c;
            } else if (h.includes("kulit")) {
                idxKlt = c;
            } else if (h.includes("sambel") || h.includes("sambal")) {
                idxSmb = c;
            } else if (h.includes("total porsi") || h.includes("jumlah porsi") || (h.includes("porsi") && !h.includes("nasi"))) {
                idxTpr = c;
            } else if (h.includes("total bayar") || h.includes("total harga") || h.includes("total nominal") || (h.includes("bayar") && !h.includes("harian"))) {
                idxTby = c;
            }
        }
    }

    const isLegacy15 = (colsNasiKrispy.length >= 2 || colsNasiBawang.length >= 2 || (lastCol === 15 && idxUss === -1 && idxKlt === -1));

    const rawOrders = orderSheet.getRange(2, 1, lastRow - 1, maxReadCols).getValues();
    const dispOrders = orderSheet.getRange(2, 1, lastRow - 1, maxReadCols).getDisplayValues();
    const notesRange = orderSheet.getRange(2, 2, lastRow - 1, 1).getNotes();

    const cleanOrders = [];
    for (let i = 0; i < rawOrders.length; i++) {
        if (isOrderSummaryRow(rawOrders[i], dispOrders[i])) continue;
        const oDate = normalizeDateStr(rawOrders[i][0] || dispOrders[i][0]);
        let oSummary = String(dispOrders[i][2] || "").trim();
        if (!oDate && !oSummary) continue;

        oSummary = oSummary
            .replace(/Nasi (Ayam )?Krispy \((Geprek|Utuh)\)/gi, "Nasi Ayam Krispy")
            .replace(/Nasi (Ayam )?Bawang \((Geprek|Utuh)\)/gi, "Nasi Ayam Bawang");

        let valNk = 0;
        if (colsNasiKrispy.length > 0) {
            for (let k = 0; k < colsNasiKrispy.length; k++) {
                valNk += Number(String(dispOrders[i][colsNasiKrispy[k]] || "").replace(/\D/g, "")) || 0;
            }
        } else if (isLegacy15) {
            valNk = (Number(String(dispOrders[i][3]).replace(/\D/g, "")) || 0) + (Number(String(dispOrders[i][4]).replace(/\D/g, "")) || 0);
        } else {
            valNk = Number(String(dispOrders[i][3]).replace(/\D/g, "")) || 0;
        }

        let valNb = 0;
        if (colsNasiBawang.length > 0) {
            for (let k = 0; k < colsNasiBawang.length; k++) {
                valNb += Number(String(dispOrders[i][colsNasiBawang[k]] || "").replace(/\D/g, "")) || 0;
            }
        } else if (isLegacy15) {
            valNb = (Number(String(dispOrders[i][7]).replace(/\D/g, "")) || 0) + (Number(String(dispOrders[i][8]).replace(/\D/g, "")) || 0);
        } else {
            valNb = Number(String(dispOrders[i][4]).replace(/\D/g, "")) || 0;
        }

        let valAkg = idxAkg >= 0 ? (Number(String(dispOrders[i][idxAkg]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][5]).replace(/\D/g, "")) || 0);
        let valAbg = idxAbg >= 0 ? (Number(String(dispOrders[i][idxAbg]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][6]).replace(/\D/g, "")) || 0);
        let valAku = idxAku >= 0 ? (Number(String(dispOrders[i][idxAku]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][7]).replace(/\D/g, "")) || 0);
        let valAbu = idxAbu >= 0 ? (Number(String(dispOrders[i][idxAbu]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][8]).replace(/\D/g, "")) || 0);
        let valUss = idxUss >= 0 ? (Number(String(dispOrders[i][idxUss]).replace(/\D/g, "")) || 0) : 0;
        let valKlt = idxKlt >= 0 ? (Number(String(dispOrders[i][idxKlt]).replace(/\D/g, "")) || 0) : 0;
        if (idxUss === -1 && oSummary) {
            const mUss = oSummary.match(/\b(\d+)\s*x\s*\+?\s*usus\b/i);
            if (mUss) valUss = parseInt(mUss[1], 10) || 0;
        }
        if (idxKlt === -1 && oSummary) {
            const mKlt = oSummary.match(/\b(\d+)\s*x\s*\+?\s*kulit\b/i);
            if (mKlt) valKlt = parseInt(mKlt[1], 10) || 0;
        }
        let valSmb = idxSmb >= 0 ? (Number(String(dispOrders[i][idxSmb]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][9]).replace(/\D/g, "")) || 0);
        let valNsp = idxNsp >= 0 ? (Number(String(dispOrders[i][idxNsp]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][10]).replace(/\D/g, "")) || 0);

        const sumLow = oSummary.toLowerCase();
        if (valAbg === 0 && (sumLow.includes("ayam bawang (geprek)") || sumLow.includes("ayam bawang aja (geprek)"))) {
            if (valSmb > 0 && !sumLow.includes("+sambel") && !sumLow.includes("sambal")) {
                valAbg = valSmb;
                valSmb = 0;
            } else {
                valAbg = 1;
            }
        }
        if (valAkg === 0 && (sumLow.includes("ayam krispy (geprek)") || sumLow.includes("ayam krispy aja (geprek)"))) {
            valAkg = 1;
        }
        if (valAbu === 0 && (sumLow.includes("ayam bawang (utuh)") || sumLow.includes("ayam bawang aja (utuh)"))) {
            if (valNsp > 0 && !sumLow.includes("nasi putih") && !sumLow.includes("+nasi")) {
                valAbu = valNsp;
                valNsp = 0;
            } else {
                valAbu = 1;
            }
        }
        if (valAku === 0 && (sumLow.includes("ayam krispy (utuh)") || sumLow.includes("ayam krispy aja (utuh)"))) {
            valAku = 1;
        }

        let valTpr = idxTpr >= 0 ? (Number(String(dispOrders[i][idxTpr]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][11]).replace(/\D/g, "")) || 0);
        const calcPorsi = valNk + valNb + valAkg + valAbg + valAku + valAbu;
        if (valTpr === 0 || valTpr < calcPorsi) valTpr = calcPorsi;

        let valTby = idxTby >= 0 ? (Number(String(dispOrders[i][idxTby]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][12]).replace(/\D/g, "")) || 0);
        if (valTby === 0 && dispOrders[i].length > 14) {
            valTby = Number(String(dispOrders[i][14] || "").replace(/\D/g, "")) || 0;
        }
        const calcPrice = (valNk * 10000) + (valNb * 10000) + (valAkg * 8000) + (valAbg * 8000) + (valAku * 7000) + (valAbu * 7000) + (valUss * 1000) + (valKlt * 1000) + (valSmb * 1000) + (valNsp * 3000);
        if (valTby === 0 && calcPrice > 0) valTby = calcPrice;

        const nums = [valNk, valNb, valAkg, valAbg, valAku, valAbu, valUss, valKlt, valSmb, valNsp, valTpr, valTby];
        const noteId = (notesRange[i] && notesRange[i][0]) ? String(notesRange[i][0]).trim() : "";
        const payMethod = idxPay >= 0 ? normalizePaymentMethod(dispOrders[i][idxPay]) : "TUNAI";

        cleanOrders.push({
            date: oDate,
            time: String(dispOrders[i][1] || "").replace(/^'+/, "").trim(),
            summary: oSummary,
            nums: nums,
            noteId: noteId,
            paymentMethod: payMethod
        });
    }

    formatOrderHeaderStyle(orderSheet);

    if (cleanOrders.length === 0) {
        safeClearDataRows(orderSheet, ORDER_HEADERS.length);
        return;
    }

    const dateOrder = [];
    const groupsMap = {};
    for (let i = 0; i < cleanOrders.length; i++) {
        const ord = cleanOrders[i];
        const dKey = ord.date || Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
        if (!groupsMap[dKey]) {
            groupsMap[dKey] = [];
            dateOrder.push(dKey);
        }
        groupsMap[dKey].push(ord);
    }

    const outRows = [];
    const bgRows = [];
    const fontWeights = [];
    const fontColors = [];
    const hAligns = [];
    const numFormats = [];
    const notesMatrix = [];

    const rowAlign = [
        "center", "center", "left",
        "center", "center", "center", "center",
        "center", "center", "center", "center",
        "center", "center", "center", "right", "right", "center"
    ];
    const rowFormat = [
        "@", "@", "@",
        "0", "0", "0", "0",
        "0", "0", "0", "0",
        "0", "0", "0", "#,##0", "#,##0", "@"
    ];

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const groupOrders = groupsMap[dKey];
        let totalPemasukanHarian = 0;

        for (let j = 0; j < groupOrders.length; j++) {
            totalPemasukanHarian += Number(groupOrders[j].nums[11]) || 0;
        }

        for (let j = 0; j < groupOrders.length; j++) {
            const ord = groupOrders[j];
            const dailyTotalVal = (j === 0) ? totalPemasukanHarian : "";
            const payMethod = normalizePaymentMethod(ord.paymentMethod);

            outRows.push([
                "'" + dKey,
                "'" + ord.time,
                ord.summary,
                ord.nums[0], ord.nums[1], ord.nums[2], ord.nums[3],
                ord.nums[4], ord.nums[5], ord.nums[6], ord.nums[7],
                ord.nums[8], ord.nums[9], ord.nums[10], ord.nums[11],
                dailyTotalVal,
                payMethod
            ]);
            notesMatrix.push(ord.noteId || "");

            const rowBg = new Array(ORDER_HEADERS.length).fill("#FFFFFF");
            const rowFw = new Array(ORDER_HEADERS.length).fill("normal");
            const rowFc = new Array(ORDER_HEADERS.length).fill("#18181B");

            if (j === 0) {
                rowBg[15] = "#DCFCE7";
                rowFw[15] = "bold";
                rowFc[15] = "#14532D";
            }

            if (payMethod === "QRIS") {
                rowBg[16] = "#E0F2FE";
                rowFw[16] = "bold";
                rowFc[16] = "#0369A1";
            } else {
                rowFc[16] = "#71717A";
            }

            for (let c = 0; c < 11; c++) {
                const val = Number(ord.nums[c]) || 0;
                if (val >= 1) {
                    rowBg[3 + c] = "#FEF08A";
                    rowFw[3 + c] = "bold";
                    rowFc[3 + c] = "#713F12";
                } else {
                    rowFc[3 + c] = "#71717A";
                }
            }

            bgRows.push(rowBg);
            fontWeights.push(rowFw);
            fontColors.push(rowFc);
            hAligns.push(rowAlign);
            numFormats.push(rowFormat);
        }

        if (g < dateOrder.length - 1) {
            outRows.push(new Array(ORDER_HEADERS.length).fill(""));
            notesMatrix.push("");
            bgRows.push(new Array(ORDER_HEADERS.length).fill("#DCFCE7"));
            fontWeights.push(new Array(ORDER_HEADERS.length).fill("normal"));
            fontColors.push(new Array(ORDER_HEADERS.length).fill("#18181B"));
            hAligns.push(rowAlign);
            numFormats.push(new Array(ORDER_HEADERS.length).fill("@"));
        }
    }

    const targetLastRow = 1 + outRows.length;
    if (lastRow > targetLastRow) {
        try {
            orderSheet.deleteRows(targetLastRow + 1, lastRow - targetLastRow);
        } catch (e) {
            orderSheet.getRange(targetLastRow + 1, 1, lastRow - targetLastRow, ORDER_HEADERS.length).clearContent().clearFormat().clearNote();
        }
    }

    const range = orderSheet.getRange(2, 1, outRows.length, ORDER_HEADERS.length);
    range.setValues(outRows);
    range.setBackgrounds(bgRows);
    range.setFontWeights(fontWeights);
    range.setFontColors(fontColors);
    range.setHorizontalAlignments(hAligns);
    range.setNumberFormats(numFormats);
    range.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);

    for (let r = 0; r < outRows.length; r++) {
        const isDivider = (!outRows[r][0] && !outRows[r][2]);
        orderSheet.setRowHeight(r + 2, isDivider ? 24 : 28);
    }

    const noteCol = notesMatrix.map(n => [n]);
    orderSheet.getRange(2, 2, outRows.length, 1).setNotes(noteCol);

    if (!skipNotify) {
        notifyAppOnSheetChange();
    }
}

function simpanKeSheetPesanan(ord) {
    const orderId = String(ord.id || ord.orderId || "").trim();
    const cache = CacheService.getScriptCache();

    if (orderId && cache) {
        if (cache.get("ORD_" + orderId)) {
            return { status: "ALREADY_SAVED", id: orderId };
        }
    }

    const wibCheckDate = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const targetMonthOrd = (normalizeDateStr(ord.date) || wibCheckDate).slice(0, 7);
    if (isMonthArchived(targetMonthOrd)) {
        const archRes = archiveSaveOrder(targetMonthOrd, ord);
        if (orderId && cache && (archRes.status === "ORDER_SAVED" || archRes.status === "ALREADY_SAVED")) {
            cache.put("ORD_" + orderId, "1", 21600);
        }
        return archRes;
    }

    const orderSheet = getOrInitOrderSheet();
    let lastRow = orderSheet.getLastRow();
    let lastCol = orderSheet.getLastColumn();

    if (lastRow > 1) {
        const h10 = lastCol >= 10 ? String(orderSheet.getRange(1, 10).getDisplayValue() || "").trim().toLowerCase() : "";
        if (lastCol < ORDER_HEADERS.length || !h10.includes("usus")) {
            rapikanJedaHarianPesanan(orderSheet, true);
            lastRow = orderSheet.getLastRow();
            lastCol = orderSheet.getLastColumn();
        }
    }

    if (lastCol > ORDER_HEADERS.length) {
        try {
            orderSheet.deleteColumns(ORDER_HEADERS.length + 1, lastCol - ORDER_HEADERS.length);
        } catch (delErr) {
            rapikanJedaHarianPesanan(orderSheet, true);
            lastRow = orderSheet.getLastRow();
        }
    }

    if (orderId && lastRow > 1) {
        const checkCount = Math.min(200, lastRow - 1);
        const notes = orderSheet.getRange(lastRow - checkCount + 1, 2, checkCount, 1).getNotes();
        for (let r = notes.length - 1; r >= 0; r--) {
            if (notes[r][0] === orderId) {
                if (cache) cache.put("ORD_" + orderId, "1", 21600);
                return { status: "ALREADY_SAVED", id: orderId };
            }
        }
    }

    const wibNowDate = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");
    const oDate = normalizeDateStr(ord.date) || wibNowDate;
    const oTime = String(ord.time || wibNowTime).replace(/^'+/, "").trim();
    const oSummary = sanitizeSpreadsheetText(
        String(ord.summary || "").trim()
            .replace(/Nasi (Ayam )?Krispy \((Geprek|Utuh)\)/gi, "Nasi Ayam Krispy")
            .replace(/Nasi (Ayam )?Bawang \((Geprek|Utuh)\)/gi, "Nasi Ayam Bawang")
    );

    const nasiKrispy = Number(ord.nasi_krispy || 0);
    const nasiBawang = Number(ord.nasi_bawang || 0);
    const akg = Number(ord.ayam_krispy_aja_geprek || 0);
    const abg = Number(ord.ayam_bawang_aja_geprek || 0);
    const aku = Number(ord.ayam_krispy_aja_utuh || 0);
    const abu = Number(ord.ayam_bawang_aja_utuh || 0);
    const uss = Number(ord.menu_usus || 0);
    const klt = Number(ord.menu_kulit || 0);
    const smb = Number(ord.extra_sambel || 0);
    const nsp = Number(ord.nasi_putih || 0);
    const tpr = Number(ord.totalPorsi || 0) || (nasiKrispy + nasiBawang + akg + abg + aku + abu);
    const tby = Number(ord.totalPrice || 0);
    const payMethod = normalizePaymentMethod(ord.paymentMethod || ord.metodeBayar);
    const itemNums = [nasiKrispy, nasiBawang, akg, abg, aku, abu, uss, klt, smb, nsp, tpr];

    let lastOrderDate = "";
    let lastOrderRowIdx = -1;
    let firstRowOfTargetDate = -1;
    let currentDailyTotal = 0;

    if (lastRow > 1) {
        const readRows = Math.min(200, lastRow - 1);
        const startR = lastRow - readRows + 1;
        const dispData = orderSheet.getRange(startR, 1, readRows, 16).getDisplayValues();

        for (let k = dispData.length - 1; k >= 0; k--) {
            const cellDate = normalizeDateStr(dispData[k][0]);
            const cellSummary = String(dispData[k][2] || "").trim();
            if (cellDate && !isOrderSummaryRow([cellDate], [cellDate, "", cellSummary])) {
                if (!lastOrderDate) {
                    lastOrderDate = cellDate;
                    lastOrderRowIdx = startR + k;
                }
                if (cellDate === oDate) {
                    firstRowOfTargetDate = startR + k;
                    const totVal = Number(String(dispData[k][15] || "").replace(/\D/g, "")) || 0;
                    if (totVal > 0 && currentDailyTotal === 0) {
                        currentDailyTotal = totVal;
                    }
                }
            }
        }

        // Fallback hanya jika dalam 1 hari transaksi melebihi 200 baris sehingga baris pertama hari ini belum terbaca
        if (startR > 2 && firstRowOfTargetDate === startR && currentDailyTotal === 0) {
            const extraData = orderSheet.getRange(2, 1, startR - 2, 16).getDisplayValues();
            for (let k = extraData.length - 1; k >= 0; k--) {
                const cellDate = normalizeDateStr(extraData[k][0]);
                const cellSummary = String(extraData[k][2] || "").trim();
                if (cellDate === oDate && !isOrderSummaryRow([cellDate], [cellDate, "", cellSummary])) {
                    firstRowOfTargetDate = 2 + k;
                    const totVal = Number(String(extraData[k][15] || "").replace(/\D/g, "")) || 0;
                    if (totVal > 0 && currentDailyTotal === 0) {
                        currentDailyTotal = totVal;
                    }
                } else if (cellDate && cellDate !== oDate) {
                    break;
                }
            }
        }
    }

    const isSameDay = (lastOrderDate === oDate && lastOrderRowIdx > 0);

    if (isSameDay) {
        const nextRowIdx = lastOrderRowIdx + 1;
        const newRowRange = orderSheet.getRange(nextRowIdx, 1, 1, ORDER_HEADERS.length);
        newRowRange.setValues([[
            "'" + oDate,
            "'" + oTime,
            oSummary,
            nasiKrispy,
            nasiBawang,
            akg,
            abg,
            aku,
            abu,
            uss,
            klt,
            smb,
            nsp,
            tpr,
            tby,
            "",
            payMethod
        ]]);

        if (orderId) {
            orderSheet.getRange(nextRowIdx, 2).setNote(orderId);
            if (cache) cache.put("ORD_" + orderId, "1", 21600);
        }

        formatSingleOrderRow(orderSheet, nextRowIdx, itemNums, false, payMethod);

        if (firstRowOfTargetDate > 0) {
            orderSheet.getRange(firstRowOfTargetDate, 16).setValue(currentDailyTotal + tby);
        }

        SpreadsheetApp.flush();
        const verifiedNote = orderId ? String(orderSheet.getRange(nextRowIdx, 2).getNote() || "").trim() : "";
        return { status: "ORDER_SAVED", id: orderId, row: nextRowIdx, verified: !orderId || verifiedNote === orderId };
    }

    if (lastOrderDate && (firstRowOfTargetDate > 0 || oDate < lastOrderDate)) {
        const appendIdx = lastRow + 1;
        orderSheet.getRange(appendIdx, 1, 1, ORDER_HEADERS.length).setValues([[
            "'" + oDate,
            "'" + oTime,
            oSummary,
            nasiKrispy,
            nasiBawang,
            akg,
            abg,
            aku,
            abu,
            uss,
            klt,
            smb,
            nsp,
            tpr,
            tby,
            "",
            payMethod
        ]]);
        if (orderId) {
            orderSheet.getRange(appendIdx, 2).setNote(orderId);
            if (cache) cache.put("ORD_" + orderId, "1", 21600);
        }
        rapikanJedaHarianPesanan(orderSheet, true);
        SpreadsheetApp.flush();
        return { status: "ORDER_SAVED", id: orderId, verified: true };
    }

    if (lastOrderRowIdx > 1) {
        const prevBg = String(orderSheet.getRange(lastOrderRowIdx, 1).getBackground() || "").toUpperCase();
        if (prevBg === "#DCFCE7") {
            orderSheet.getRange(lastOrderRowIdx, 1, 1, 3).setBackground("#FFFFFF");
            orderSheet.getRange(lastOrderRowIdx, 15, 1, 1).setBackground("#FFFFFF");
            const prevNums = orderSheet.getRange(lastOrderRowIdx, 4, 1, 11).getValues()[0];
            for (let c = 0; c < 11; c++) {
                const v = Number(prevNums[c]) || 0;
                orderSheet.getRange(lastOrderRowIdx, 4 + c).setBackground(v >= 1 ? "#FEF08A" : "#FFFFFF");
            }
        }
    }

    const candDivIdx = (lastOrderRowIdx > 0) ? (lastOrderRowIdx + 1) : 2;
    let divIdx = candDivIdx;
    let newRowIdx = candDivIdx + 1;

    if (lastOrderRowIdx > 1) {
        const checkValA = String(orderSheet.getRange(candDivIdx, 1).getDisplayValue() || "").trim();
        const checkValC = String(orderSheet.getRange(candDivIdx, 3).getDisplayValue() || "").trim();
        const checkBg = String(orderSheet.getRange(candDivIdx, 1).getBackground() || "").toUpperCase();
        const hasDivider = (!checkValA && !checkValC && checkBg === "#DCFCE7");

        if (!hasDivider) {
            const divRange = orderSheet.getRange(candDivIdx, 1, 1, ORDER_HEADERS.length);
            divRange.setValues([new Array(ORDER_HEADERS.length).fill("")]);
            divRange.setBackground("#DCFCE7")
                .setFontColor("#18181B")
                .setFontWeight("normal")
                .setHorizontalAlignment("center")
                .setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);
            orderSheet.setRowHeight(candDivIdx, 24);
        }
        divIdx = candDivIdx;
        newRowIdx = divIdx + 1;
    } else {
        newRowIdx = 2;
    }

    const newRowRange = orderSheet.getRange(newRowIdx, 1, 1, ORDER_HEADERS.length);
    newRowRange.setValues([[
        "'" + oDate,
        "'" + oTime,
        oSummary,
        nasiKrispy,
        nasiBawang,
        akg,
        abg,
        aku,
        abu,
        uss,
        klt,
        smb,
        nsp,
        tpr,
        tby,
        tby,
        payMethod
    ]]);

    if (orderId) {
        orderSheet.getRange(newRowIdx, 2).setNote(orderId);
        if (cache) cache.put("ORD_" + orderId, "1", 21600);
    }

    formatSingleOrderRow(orderSheet, newRowIdx, itemNums, true, payMethod);

    SpreadsheetApp.flush();
    const verifiedNoteNew = orderId ? String(orderSheet.getRange(newRowIdx, 2).getNote() || "").trim() : "";
    return { status: "ORDER_SAVED", id: orderId, row: newRowIdx, verified: !orderId || verifiedNoteNew === orderId };
}

function findOrderRowIndex(orderSheet, target) {
    const lr = orderSheet.getLastRow();
    if (lr <= 1) return -1;

    const targetId = String(target.id || target.orderId || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetSummary = String(target.summary || "").trim().toLowerCase();
    const targetPrice = Number(target.totalPrice || 0);

    const readCols = Math.max(orderSheet.getLastColumn(), ORDER_HEADERS.length);
    const rawVals = orderSheet.getRange(2, 1, lr - 1, readCols).getValues();
    const dispVals = orderSheet.getRange(2, 1, lr - 1, readCols).getDisplayValues();
    const notes = orderSheet.getRange(2, 2, lr - 1, 1).getNotes();

    // Pass 1: Cari berdasarkan ID unik (ORD-...) dari baris paling bawah
    if (targetId) {
        for (let i = rawVals.length - 1; i >= 0; i--) {
            if (isOrderSummaryRow(rawVals[i], dispVals[i])) continue;
            const rowId = (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "";
            if (rowId && targetId === rowId) {
                return i + 2;
            }
        }
    }

    // Pass 2: Cari berdasarkan Tanggal + Waktu + Ringkasan/Nominal dari baris paling bawah
    for (let i = rawVals.length - 1; i >= 0; i--) {
        if (isOrderSummaryRow(rawVals[i], dispVals[i])) continue;
        const rDate = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
        const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").replace(/\./g, ":").trim();
        const rSummary = String(dispVals[i][2] || "").trim().toLowerCase();
        const rPrice = Number(String(dispVals[i][14] || "").replace(/\D/g, "")) || 0;
        const dateMatch = (!targetDate || rDate === targetDate);
        const timeMatch = (!targetTime || !rTime || rTime === targetTime || rTime.slice(0, 5) === targetTime.slice(0, 5));
        const priceMatch = (targetPrice === 0 || rPrice === targetPrice);
        const summaryMatch = (!targetSummary || rSummary === targetSummary);

        if (dateMatch && timeMatch && (priceMatch || summaryMatch)) {
            return i + 2;
        }
    }

    return -1;
}

function hapusTransaksiPesanan(target) {
    if (!target) return { status: "NOT_FOUND" };
    const tDate = normalizeDateStr(target.date);
    const tMonth = tDate ? tDate.slice(0, 7) : "";
    const targetId = String(target.id || target.orderId || "").trim();
    const cache = CacheService.getScriptCache();

    // Hybrid: coba tab arsip dulu jika tanggal berada di bulan arsip
    if (tMonth && isMonthArchived(tMonth)) {
        const archSheet = findArchiveSheet(tMonth);
        const archRes = archiveDeleteOrderInSheet(archSheet, target);
        if (archRes.status === "DELETED") {
            if (cache && targetId) cache.remove("ORD_" + targetId);
            return archRes;
        }
    }

    const orderSheet = getOrInitOrderSheet();
    const rowIdx = findOrderRowIndex(orderSheet, target);
    if (rowIdx > 1) {
        const rowId = String(orderSheet.getRange(rowIdx, 2).getNote() || "").trim();
        safeDeleteSingleRow(orderSheet, rowIdx, ORDER_HEADERS.length);
        if (cache && rowId) cache.remove("ORD_" + rowId);
        if (cache && targetId) cache.remove("ORD_" + targetId);
        rapikanJedaHarianPesanan(orderSheet, true);
        SpreadsheetApp.flush();
        return { status: "DELETED", row: rowIdx, id: targetId || rowId };
    }

    // Fallback: cari di tab arsip jika tidak ada tanggal atau meleset
    if (targetId) {
        const archSheets = listArchiveSheetsSorted();
        for (let i = archSheets.length - 1; i >= 0; i--) {
            if (archSheets[i].monthKey === tMonth) continue;
            const res = archiveDeleteOrderInSheet(archSheets[i].sheet, target);
            if (res.status === "DELETED") {
                if (cache) cache.remove("ORD_" + targetId);
                return res;
            }
        }
    }
    return { status: "NOT_FOUND" };
}

function ubahMetodeBayarPesanan(target) {
    if (!target) return { status: "NOT_FOUND" };
    const tDate = normalizeDateStr(target.date);
    const tMonth = tDate ? tDate.slice(0, 7) : "";
    const targetId = String(target.id || target.orderId || "").trim();

    if (tMonth && isMonthArchived(tMonth)) {
        const archSheet = findArchiveSheet(tMonth);
        const archRes = archiveUpdateOrderPaymentInSheet(archSheet, target);
        if (archRes.status === "UPDATED") return archRes;
    }

    const orderSheet = getOrInitOrderSheet();
    const rowIdx = findOrderRowIndex(orderSheet, target);
    if (rowIdx > 1) {
        const nextMethod = normalizePaymentMethod(target.paymentMethod || target.metodeBayar);
        const payCell = orderSheet.getRange(rowIdx, ORDER_HEADERS.length);
        payCell.setValue(nextMethod);
        payCell.setHorizontalAlignment("center");
        payCell.setNumberFormat("@");
        if (nextMethod === "QRIS") {
            payCell.setBackground("#E0F2FE").setFontWeight("bold").setFontColor("#0369A1");
        } else {
            payCell.setBackground("#FFFFFF").setFontWeight("normal").setFontColor("#71717A");
        }
        SpreadsheetApp.flush();
        return { status: "UPDATED", row: rowIdx, id: targetId, paymentMethod: nextMethod };
    }

    if (targetId) {
        const archSheets = listArchiveSheetsSorted();
        for (let i = archSheets.length - 1; i >= 0; i--) {
            if (archSheets[i].monthKey === tMonth) continue;
            const res = archiveUpdateOrderPaymentInSheet(archSheets[i].sheet, target);
            if (res.status === "UPDATED") return res;
        }
    }
    return { status: "NOT_FOUND" };
}

// =======================================================
// 3. SHEET SEMPOL (PENJUALAN SEMPOL RP 1.000 / TUSUK)
// =======================================================
function formatSingleSempolRow(sheet, rowIdx, qty, isFirstRowOfDay, paymentMethod) {
    const rowRange = sheet.getRange(rowIdx, 1, 1, SEMPOL_HEADERS.length);
    const rowAlign = ["center", "center", "left", "center", "right", "right", "center", "right", "center"];
    const rowFormat = ["@", "@", "@", "0", "#,##0", "#,##0", "0", "#,##0", "@"];
    const bgRow = new Array(SEMPOL_HEADERS.length).fill("#FFFFFF");
    const fwRow = new Array(SEMPOL_HEADERS.length).fill("normal");
    const fcRow = new Array(SEMPOL_HEADERS.length).fill("#18181B");

    if (qty >= 1) {
        bgRow[3] = "#FEF08A";
        fwRow[3] = "bold";
        fcRow[3] = "#713F12";
    }

    if (isFirstRowOfDay) {
        bgRow[6] = "#FFEDD5";
        fwRow[6] = "bold";
        fcRow[6] = "#9A3412";

        bgRow[7] = "#DCFCE7";
        fwRow[7] = "bold";
        fcRow[7] = "#14532D";
    }

    if (normalizePaymentMethod(paymentMethod) === "QRIS") {
        bgRow[8] = "#E0F2FE";
        fwRow[8] = "bold";
        fcRow[8] = "#0369A1";
    } else {
        fcRow[8] = "#71717A";
    }

    rowRange.setHorizontalAlignments([rowAlign]);
    rowRange.setNumberFormats([rowFormat]);
    rowRange.setBackgrounds([bgRow]);
    rowRange.setFontWeights([fwRow]);
    rowRange.setFontColors([fcRow]);
    rowRange.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(rowIdx, 28);
}

function rapikanJedaHarianSempol(sempolSheet, skipNotify) {
    const lastRow = sempolSheet.getLastRow();
    const lastCol = sempolSheet.getLastColumn();

    if (lastRow <= 1) {
        formatSempolHeaderStyle(sempolSheet);
        return;
    }

    const readCols = Math.max(lastCol, SEMPOL_HEADERS.length);
    const headerRow = sempolSheet.getRange(1, 1, 1, readCols).getDisplayValues()[0];
    let idxSempolPay = -1;
    for (let c = 0; c < headerRow.length; c++) {
        const h = String(headerRow[c] || "").trim().toLowerCase();
        if (h.includes("metode") || h.includes("pembayaran") || h.includes("qris")) {
            idxSempolPay = c;
            break;
        }
    }
    const rawValues = sempolSheet.getRange(2, 1, lastRow - 1, readCols).getValues();
    const dispValues = sempolSheet.getRange(2, 1, lastRow - 1, readCols).getDisplayValues();
    const notesRange = sempolSheet.getRange(2, 2, lastRow - 1, 1).getNotes();

    const cleanSempol = [];
    for (let i = 0; i < rawValues.length; i++) {
        if (isSempolSummaryRow(rawValues[i], dispValues[i])) continue;
        const sDate = normalizeDateStr(rawValues[i][0] || dispValues[i][0]);
        let sSummary = String(dispValues[i][2] || "").trim();
        let qty = Number(String(dispValues[i][3] || "").replace(/\D/g, "")) || 0;
        let unitPrice = Number(String(dispValues[i][4] || "").replace(/\D/g, "")) || SEMPOL_PRICE;
        let totalPrice = Number(String(dispValues[i][5] || "").replace(/\D/g, "")) || 0;

        if (!sDate && !sSummary && qty === 0) continue;

        if (qty === 0 && sSummary) {
            const m = sSummary.match(/(\d+)\s*x/i);
            if (m) qty = parseInt(m[1], 10) || 0;
        }
        if (qty === 0 && totalPrice >= SEMPOL_PRICE) {
            qty = Math.round(totalPrice / SEMPOL_PRICE);
        }
        if (totalPrice === 0 && qty > 0) {
            totalPrice = qty * SEMPOL_PRICE;
        }
        if (!sSummary && qty > 0) {
            sSummary = qty + "x Sempol";
        }
        if (qty <= 0) continue;

        const noteId = (notesRange[i] && notesRange[i][0]) ? String(notesRange[i][0]).trim() : "";
        const payMethod = idxSempolPay >= 0 ? normalizePaymentMethod(dispValues[i][idxSempolPay]) : "TUNAI";
        cleanSempol.push({
            date: sDate,
            time: String(dispValues[i][1] || "").replace(/^'+/, "").trim(),
            summary: sSummary,
            qty: qty,
            pricePerItem: unitPrice,
            totalPrice: totalPrice,
            noteId: noteId,
            paymentMethod: payMethod
        });
    }

    formatSempolHeaderStyle(sempolSheet);

    if (cleanSempol.length === 0) {
        safeClearDataRows(sempolSheet, SEMPOL_HEADERS.length);
        if (!skipNotify) {
            notifyAppOnSheetChange();
        }
        return;
    }

    const dateOrder = [];
    const groupsMap = {};
    for (let i = 0; i < cleanSempol.length; i++) {
        const rec = cleanSempol[i];
        const dKey = rec.date || Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
        if (!groupsMap[dKey]) {
            groupsMap[dKey] = [];
            dateOrder.push(dKey);
        }
        groupsMap[dKey].push(rec);
    }

    const outRows = [];
    const bgRows = [];
    const fontWeights = [];
    const fontColors = [];
    const hAligns = [];
    const numFormats = [];
    const notesMatrix = [];

    const rowAlign = ["center", "center", "left", "center", "right", "right", "center", "right", "center"];
    const rowFormat = ["@", "@", "@", "0", "#,##0", "#,##0", "0", "#,##0", "@"];

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const groupList = groupsMap[dKey];
        let dailyQty = 0;
        let dailyRp = 0;

        for (let j = 0; j < groupList.length; j++) {
            dailyQty += Number(groupList[j].qty) || 0;
            dailyRp += Number(groupList[j].totalPrice) || 0;
        }

        for (let j = 0; j < groupList.length; j++) {
            const rec = groupList[j];
            const dailyQtyVal = (j === 0) ? dailyQty : "";
            const dailyRpVal = (j === 0) ? dailyRp : "";
            const payMethod = normalizePaymentMethod(rec.paymentMethod);

            outRows.push([
                "'" + dKey,
                "'" + rec.time,
                rec.summary,
                rec.qty,
                rec.pricePerItem,
                rec.totalPrice,
                dailyQtyVal,
                dailyRpVal,
                payMethod
            ]);
            notesMatrix.push(rec.noteId || "");

            const rowBg = new Array(SEMPOL_HEADERS.length).fill("#FFFFFF");
            const rowFw = new Array(SEMPOL_HEADERS.length).fill("normal");
            const rowFc = new Array(SEMPOL_HEADERS.length).fill("#18181B");

            if (rec.qty >= 1) {
                rowBg[3] = "#FEF08A";
                rowFw[3] = "bold";
                rowFc[3] = "#713F12";
            }

            if (j === 0) {
                rowBg[6] = "#FFEDD5";
                rowFw[6] = "bold";
                rowFc[6] = "#9A3412";

                rowBg[7] = "#DCFCE7";
                rowFw[7] = "bold";
                rowFc[7] = "#14532D";
            }

            if (payMethod === "QRIS") {
                rowBg[8] = "#E0F2FE";
                rowFw[8] = "bold";
                rowFc[8] = "#0369A1";
            } else {
                rowFc[8] = "#71717A";
            }

            bgRows.push(rowBg);
            fontWeights.push(rowFw);
            fontColors.push(rowFc);
            hAligns.push(rowAlign);
            numFormats.push(rowFormat);
        }

        if (g < dateOrder.length - 1) {
            outRows.push(new Array(SEMPOL_HEADERS.length).fill(""));
            notesMatrix.push("");
            bgRows.push(new Array(SEMPOL_HEADERS.length).fill("#DCFCE7"));
            fontWeights.push(new Array(SEMPOL_HEADERS.length).fill("normal"));
            fontColors.push(new Array(SEMPOL_HEADERS.length).fill("#18181B"));
            hAligns.push(rowAlign);
            numFormats.push(new Array(SEMPOL_HEADERS.length).fill("@"));
        }
    }

    const targetLastRow = 1 + outRows.length;
    if (lastRow > targetLastRow) {
        try {
            sempolSheet.deleteRows(targetLastRow + 1, lastRow - targetLastRow);
        } catch (e) {
            sempolSheet.getRange(targetLastRow + 1, 1, lastRow - targetLastRow, SEMPOL_HEADERS.length).clearContent().clearFormat().clearNote();
        }
    }

    const range = sempolSheet.getRange(2, 1, outRows.length, SEMPOL_HEADERS.length);
    range.setValues(outRows);
    range.setBackgrounds(bgRows);
    range.setFontWeights(fontWeights);
    range.setFontColors(fontColors);
    range.setHorizontalAlignments(hAligns);
    range.setNumberFormats(numFormats);
    range.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);

    for (let r = 0; r < outRows.length; r++) {
        const isDivider = (!outRows[r][0] && !outRows[r][2]);
        sempolSheet.setRowHeight(r + 2, isDivider ? 24 : 28);
    }

    const noteCol = notesMatrix.map(n => [n]);
    sempolSheet.getRange(2, 2, outRows.length, 1).setNotes(noteCol);

    if (!skipNotify) {
        notifyAppOnSheetChange();
    }
}

function simpanKeSheetSempol(rec) {
    const sempolId = String(rec.id || rec.sempolId || "").trim();
    const cache = CacheService.getScriptCache();

    if (sempolId && cache) {
        if (cache.get("SMP_" + sempolId)) {
            return { status: "ALREADY_SAVED", id: sempolId };
        }
    }

    const wibCheckDateS = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const targetMonthSmp = (normalizeDateStr(rec.date) || wibCheckDateS).slice(0, 7);
    if (isMonthArchived(targetMonthSmp)) {
        const archRes = archiveSaveSempol(targetMonthSmp, rec);
        if (sempolId && cache && (archRes.status === "SEMPOL_SAVED" || archRes.status === "ALREADY_SAVED")) {
            cache.put("SMP_" + sempolId, "1", 21600);
        }
        return archRes;
    }

    const sempolSheet = getOrInitSempolSheet();
    const lastRow = sempolSheet.getLastRow();

    if (sempolId && lastRow > 1) {
        const checkCount = Math.min(200, lastRow - 1);
        const notes = sempolSheet.getRange(lastRow - checkCount + 1, 2, checkCount, 1).getNotes();
        for (let r = notes.length - 1; r >= 0; r--) {
            if (notes[r][0] === sempolId) {
                if (cache) cache.put("SMP_" + sempolId, "1", 21600);
                return { status: "ALREADY_SAVED", id: sempolId };
            }
        }
    }

    const wibNowDate = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");
    const sDate = normalizeDateStr(rec.date) || wibNowDate;
    const sTime = String(rec.time || wibNowTime).replace(/^'+/, "").trim();

    let qty = Number(rec.qty || rec.totalSempol || rec.jumlah || 0);
    let totalPrice = Number(rec.totalPrice || rec.total || rec.amount || 0);
    if (qty === 0 && totalPrice >= SEMPOL_PRICE) {
        qty = Math.round(totalPrice / SEMPOL_PRICE);
    }
    if (totalPrice === 0 && qty > 0) {
        totalPrice = qty * SEMPOL_PRICE;
    }
    const pricePerItem = Number(rec.pricePerItem || SEMPOL_PRICE);
    const sSummary = sanitizeSpreadsheetText(rec.summary || (qty + "x Sempol"));
    const payMethod = normalizePaymentMethod(rec.paymentMethod || rec.metodeBayar);

    let lastSempolDate = "";
    let lastSempolRowIdx = -1;
    let firstRowOfTargetDate = -1;
    let currentDailyQty = 0;
    let currentDailyRp = 0;

    if (lastRow > 1) {
        const readRows = Math.min(200, lastRow - 1);
        const startR = lastRow - readRows + 1;
        const dispData = sempolSheet.getRange(startR, 1, readRows, 8).getDisplayValues();

        for (let k = dispData.length - 1; k >= 0; k--) {
            const cellDate = normalizeDateStr(dispData[k][0]);
            const cellSummary = String(dispData[k][2] || "").trim();
            const cellQty = Number(String(dispData[k][3] || "").replace(/\D/g, "")) || 0;
            if (cellDate && (cellSummary || cellQty > 0) && !isSempolSummaryRow([cellDate], [cellDate, "", cellSummary])) {
                if (!lastSempolDate) {
                    lastSempolDate = cellDate;
                    lastSempolRowIdx = startR + k;
                }
                if (cellDate === sDate) {
                    firstRowOfTargetDate = startR + k;
                    const qVal = Number(String(dispData[k][6] || "").replace(/\D/g, "")) || 0;
                    const rpVal = Number(String(dispData[k][7] || "").replace(/\D/g, "")) || 0;
                    if (qVal > 0 && currentDailyQty === 0) currentDailyQty = qVal;
                    if (rpVal > 0 && currentDailyRp === 0) currentDailyRp = rpVal;
                }
            }
        }

        // Fallback hanya jika dalam 1 hari transaksi sempol melebihi 200 baris sehingga baris pertama hari ini belum terbaca
        if (startR > 2 && firstRowOfTargetDate === startR && (currentDailyQty === 0 || currentDailyRp === 0)) {
            const extraData = sempolSheet.getRange(2, 1, startR - 2, 8).getDisplayValues();
            for (let k = extraData.length - 1; k >= 0; k--) {
                const cellDate = normalizeDateStr(extraData[k][0]);
                const cellSummary = String(extraData[k][2] || "").trim();
                const cellQty = Number(String(extraData[k][3] || "").replace(/\D/g, "")) || 0;
                if (cellDate === sDate && (cellSummary || cellQty > 0) && !isSempolSummaryRow([cellDate], [cellDate, "", cellSummary])) {
                    firstRowOfTargetDate = 2 + k;
                    const qVal = Number(String(extraData[k][6] || "").replace(/\D/g, "")) || 0;
                    const rpVal = Number(String(extraData[k][7] || "").replace(/\D/g, "")) || 0;
                    if (qVal > 0 && currentDailyQty === 0) currentDailyQty = qVal;
                    if (rpVal > 0 && currentDailyRp === 0) currentDailyRp = rpVal;
                } else if (cellDate && cellDate !== sDate) {
                    break;
                }
            }
        }
    }

    const isSameDay = (lastSempolDate === sDate && lastSempolRowIdx > 0);

    if (isSameDay) {
        const nextRowIdx = lastSempolRowIdx + 1;
        const newRowRange = sempolSheet.getRange(nextRowIdx, 1, 1, SEMPOL_HEADERS.length);
        newRowRange.setValues([[
            "'" + sDate,
            "'" + sTime,
            sSummary,
            qty,
            pricePerItem,
            totalPrice,
            "",
            "",
            payMethod
        ]]);

        if (sempolId) {
            sempolSheet.getRange(nextRowIdx, 2).setNote(sempolId);
            if (cache) cache.put("SMP_" + sempolId, "1", 21600);
        }

        formatSingleSempolRow(sempolSheet, nextRowIdx, qty, false, payMethod);

        if (firstRowOfTargetDate > 0) {
            sempolSheet.getRange(firstRowOfTargetDate, 7, 1, 2).setValues([[
                currentDailyQty + qty,
                currentDailyRp + totalPrice
            ]]);
        }

        SpreadsheetApp.flush();
        const verifiedNote = sempolId ? String(sempolSheet.getRange(nextRowIdx, 2).getNote() || "").trim() : "";
        return { status: "SEMPOL_SAVED", id: sempolId, row: nextRowIdx, verified: !sempolId || verifiedNote === sempolId };
    }

    if (lastSempolDate && (firstRowOfTargetDate > 0 || sDate < lastSempolDate)) {
        const appendIdx = lastRow + 1;
        sempolSheet.getRange(appendIdx, 1, 1, SEMPOL_HEADERS.length).setValues([[
            "'" + sDate,
            "'" + sTime,
            sSummary,
            qty,
            pricePerItem,
            totalPrice,
            "",
            "",
            payMethod
        ]]);
        if (sempolId) {
            sempolSheet.getRange(appendIdx, 2).setNote(sempolId);
            if (cache) cache.put("SMP_" + sempolId, "1", 21600);
        }
        rapikanJedaHarianSempol(sempolSheet, true);
        SpreadsheetApp.flush();
        return { status: "SEMPOL_SAVED", id: sempolId, verified: true };
    }

    const candDivIdx = (lastSempolRowIdx > 0) ? (lastSempolRowIdx + 1) : 2;
    let newRowIdx = 2;

    if (lastSempolRowIdx > 1) {
        const checkValA = String(sempolSheet.getRange(candDivIdx, 1).getDisplayValue() || "").trim();
        const checkValC = String(sempolSheet.getRange(candDivIdx, 3).getDisplayValue() || "").trim();
        const checkBg = String(sempolSheet.getRange(candDivIdx, 1).getBackground() || "").toUpperCase();
        const hasDivider = (!checkValA && !checkValC && checkBg === "#DCFCE7");

        if (!hasDivider) {
            const divRange = sempolSheet.getRange(candDivIdx, 1, 1, SEMPOL_HEADERS.length);
            divRange.setValues([new Array(SEMPOL_HEADERS.length).fill("")]);
            divRange.setBackground("#DCFCE7")
                .setFontColor("#18181B")
                .setFontWeight("normal")
                .setHorizontalAlignment("center")
                .setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);
            sempolSheet.setRowHeight(candDivIdx, 24);
        }
        newRowIdx = candDivIdx + 1;
    }

    const newRowRange = sempolSheet.getRange(newRowIdx, 1, 1, SEMPOL_HEADERS.length);
    newRowRange.setValues([[
        "'" + sDate,
        "'" + sTime,
        sSummary,
        qty,
        pricePerItem,
        totalPrice,
        qty,
        totalPrice,
        payMethod
    ]]);

    if (sempolId) {
        sempolSheet.getRange(newRowIdx, 2).setNote(sempolId);
        if (cache) cache.put("SMP_" + sempolId, "1", 21600);
    }

    formatSingleSempolRow(sempolSheet, newRowIdx, qty, true, payMethod);

    SpreadsheetApp.flush();
    const verifiedNoteNew = sempolId ? String(sempolSheet.getRange(newRowIdx, 2).getNote() || "").trim() : "";
    return { status: "SEMPOL_SAVED", id: sempolId, row: newRowIdx, verified: !sempolId || verifiedNoteNew === sempolId };
}

function hapusTransaksiSempol(target) {
    if (!target) return { status: "NOT_FOUND" };
    const targetId = String(target.id || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const tMonth = targetDate ? targetDate.slice(0, 7) : "";
    const cache = CacheService.getScriptCache();

    if (tMonth && isMonthArchived(tMonth)) {
        const archSheet = findArchiveSheet(tMonth);
        const archRes = archiveDeleteSempolInSheet(archSheet, target);
        if (archRes.status === "DELETED") {
            if (cache && targetId) cache.remove("SMP_" + targetId);
            return archRes;
        }
    }

    const sempolSheet = getOrInitSempolSheet();
    const lr = sempolSheet.getLastRow();
    if (lr > 1) {
        const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
        const targetQty = Number(target.qty || target.totalSempol || 0);

        const dispVals = sempolSheet.getRange(2, 1, lr - 1, 6).getDisplayValues();
        const notes = sempolSheet.getRange(2, 2, lr - 1, 1).getNotes();

        if (targetId) {
            for (let i = dispVals.length - 1; i >= 0; i--) {
                if (isSempolSummaryRow(null, dispVals[i])) continue;
                const rowId = (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "";
                if (rowId && targetId === rowId) {
                    safeDeleteSingleRow(sempolSheet, i + 2, SEMPOL_HEADERS.length);
                    if (cache) cache.remove("SMP_" + targetId);
                    rapikanJedaHarianSempol(sempolSheet, true);
                    SpreadsheetApp.flush();
                    return { status: "DELETED", row: i + 2, id: targetId };
                }
            }
        }

        for (let i = dispVals.length - 1; i >= 0; i--) {
            if (isSempolSummaryRow(null, dispVals[i])) continue;
            const rDate = normalizeDateStr(dispVals[i][0]);
            const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").replace(/\./g, ":").trim();
            const rQty = Number(String(dispVals[i][3] || "").replace(/\D/g, "")) || 0;
            const dateMatch = (!targetDate || rDate === targetDate);
            const timeMatch = (!targetTime || !rTime || rTime === targetTime || rTime.slice(0, 5) === targetTime.slice(0, 5));
            if (dateMatch && timeMatch && (targetQty === 0 || rQty === targetQty)) {
                const rowId = (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "";
                safeDeleteSingleRow(sempolSheet, i + 2, SEMPOL_HEADERS.length);
                if (cache && rowId) cache.remove("SMP_" + rowId);
                if (cache && targetId) cache.remove("SMP_" + targetId);
                rapikanJedaHarianSempol(sempolSheet, true);
                SpreadsheetApp.flush();
                return { status: "DELETED", row: i + 2 };
            }
        }

        for (let i = dispVals.length - 1; i >= 0; i--) {
            if (isSempolSummaryRow(null, dispVals[i])) continue;
            const rDate = normalizeDateStr(dispVals[i][0]);
            const rQty = Number(String(dispVals[i][3] || "").replace(/\D/g, "")) || 0;
            if ((!targetDate || rDate === targetDate) && (targetQty === 0 || rQty === targetQty)) {
                const rowId = (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "";
                safeDeleteSingleRow(sempolSheet, i + 2, SEMPOL_HEADERS.length);
                if (cache && rowId) cache.remove("SMP_" + rowId);
                if (cache && targetId) cache.remove("SMP_" + targetId);
                rapikanJedaHarianSempol(sempolSheet, true);
                SpreadsheetApp.flush();
                return { status: "DELETED", row: i + 2 };
            }
        }
    }

    if (targetId) {
        const archSheets = listArchiveSheetsSorted();
        for (let i = archSheets.length - 1; i >= 0; i--) {
            if (archSheets[i].monthKey === tMonth) continue;
            const res = archiveDeleteSempolInSheet(archSheets[i].sheet, target);
            if (res.status === "DELETED") {
                if (cache) cache.remove("SMP_" + targetId);
                return res;
            }
        }
    }

    return { status: "NOT_FOUND" };
}

function findSempolRowIndex(sempolSheet, target) {
    const lr = sempolSheet.getLastRow();
    if (lr <= 1) return -1;

    const targetId = String(target.id || "").trim();
    const targetDate = normalizeDateStr(target.date);
    const targetTime = String(target.time || "").replace(/^'+/, "").replace(/\./g, ":").trim();
    const targetQty = Number(target.qty || target.totalSempol || 0);

    const rawVals = sempolSheet.getRange(2, 1, lr - 1, 6).getValues();
    const dispVals = sempolSheet.getRange(2, 1, lr - 1, 6).getDisplayValues();
    const notes = sempolSheet.getRange(2, 2, lr - 1, 1).getNotes();

    if (targetId) {
        for (let i = rawVals.length - 1; i >= 0; i--) {
            if (isSempolSummaryRow(rawVals[i], dispVals[i])) continue;
            const rowId = (notes[i] && notes[i][0]) ? String(notes[i][0]).trim() : "";
            if (rowId && targetId === rowId) {
                return i + 2;
            }
        }
    }

    for (let i = rawVals.length - 1; i >= 0; i--) {
        if (isSempolSummaryRow(rawVals[i], dispVals[i])) continue;
        const rDate = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
        const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").replace(/\./g, ":").trim();
        const rQty = Number(String(dispVals[i][3] || "").replace(/\D/g, "")) || 0;
        const dateMatch = (!targetDate || rDate === targetDate);
        const timeMatch = (!targetTime || !rTime || rTime === targetTime || rTime.slice(0, 5) === targetTime.slice(0, 5));

        if (dateMatch && timeMatch && (targetQty === 0 || rQty === targetQty)) {
            return i + 2;
        }
    }

    return -1;
}

function ubahMetodeBayarSempol(target) {
    if (!target) return { status: "NOT_FOUND" };
    const targetId = String(target.id || "").trim();
    const tDate = normalizeDateStr(target.date);
    const tMonth = tDate ? tDate.slice(0, 7) : "";

    if (tMonth && isMonthArchived(tMonth)) {
        const archSheet = findArchiveSheet(tMonth);
        const archRes = archiveUpdateSempolPaymentInSheet(archSheet, target);
        if (archRes.status === "UPDATED") return archRes;
    }

    const sempolSheet = getOrInitSempolSheet();
    const rowIdx = findSempolRowIndex(sempolSheet, target);
    if (rowIdx > 1) {
        const nextMethod = normalizePaymentMethod(target.paymentMethod || target.metodeBayar);
        const payCell = sempolSheet.getRange(rowIdx, SEMPOL_HEADERS.length);
        payCell.setValue(nextMethod);
        payCell.setHorizontalAlignment("center");
        payCell.setNumberFormat("@");
        if (nextMethod === "QRIS") {
            payCell.setBackground("#E0F2FE").setFontWeight("bold").setFontColor("#0369A1");
        } else {
            payCell.setBackground("#FFFFFF").setFontWeight("normal").setFontColor("#71717A");
        }
        SpreadsheetApp.flush();
        return { status: "UPDATED", row: rowIdx, id: targetId, paymentMethod: nextMethod };
    }

    if (targetId) {
        const archSheets = listArchiveSheetsSorted();
        for (let i = archSheets.length - 1; i >= 0; i--) {
            if (archSheets[i].monthKey === tMonth) continue;
            const res = archiveUpdateSempolPaymentInSheet(archSheets[i].sheet, target);
            if (res.status === "UPDATED") return res;
        }
    }
    return { status: "NOT_FOUND" };
}

// =======================================================
// 4. GEMINI AI VISION FALLBACK (SCAN NOTA BELANJA)
// =======================================================
function scanNotaWithGemini(photoBase64) {
    if (!photoBase64 || !String(photoBase64).includes(",")) {
        return { status: "EMPTY", items: [] };
    }
    const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
    if (!apiKey) {
        return { status: "NO_API_KEY", items: [] };
    }

    const parts = String(photoBase64).split(",");
    const mimeMatch = parts[0].match(/:(.*?);/);
    const mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
    const base64Clean = parts[1];

    const promptText = [
        "Ekstrak daftar belanja dari foto nota berikut menjadi JSON array murni.",
        "Format tiap objek: {\"desc\": \"Nama Barang\", \"weight\": \"berat/satuan jika ada (misal 8 kg, 2 ikat, atau kosong)\", \"amount\": total_harga_angka_bulat_rupiah}.",
        "Abaikan baris subtotal/total akhir/kembalian. Hanya kembalikan JSON array."
    ].join(" ");

    const requestBody = {
        contents: [{
            parts: [
                { text: promptText },
                { inline_data: { mime_type: mimeType, data: base64Clean } }
            ]
        }],
        generationConfig: {
            temperature: 0.1,
            responseMimeType: "application/json"
        }
    };

    const models = ["gemini-2.5-flash", "gemini-1.5-flash"];
    for (let m = 0; m < models.length; m++) {
        try {
            const url = "https://generativelanguage.googleapis.com/v1beta/models/" + models[m] + ":generateContent?key=" + apiKey;
            const res = UrlFetchApp.fetch(url, {
                method: "post",
                contentType: "application/json",
                payload: JSON.stringify(requestBody),
                muteHttpExceptions: true
            });
            if (res.getResponseCode() === 200) {
                const json = JSON.parse(res.getContentText());
                const rawText = json.candidates &&
                    json.candidates[0] &&
                    json.candidates[0].content &&
                    json.candidates[0].content.parts &&
                    json.candidates[0].content.parts[0] &&
                    json.candidates[0].content.parts[0].text;
                if (rawText) {
                    const cleaned = String(rawText).replace(/^```json\s*/i, "").replace(/```$/i, "").trim();
                    const parsed = JSON.parse(cleaned);
                    const arr = Array.isArray(parsed) ? parsed : (Array.isArray(parsed.items) ? parsed.items : []);
                    const validItems = arr.map(it => ({
                        desc: String(it.desc || it.name || "").trim(),
                        weight: String(it.weight || "").trim(),
                        amount: Number(String(it.amount || it.price || 0).replace(/\D/g, "")) || 0
                    })).filter(it => it.desc && it.amount > 0);
                    return { status: "OK", items: validItems };
                }
            }
        } catch (e) { }
    }
    return { status: "EMPTY", items: [] };
}

function setelGeminiApiKeyDialog() {
    const ui = SpreadsheetApp.getUi();
    const res = ui.prompt(
        "Setel GEMINI_API_KEY",
        "Masukkan API Key Google Gemini untuk fitur Scan Nota AI:",
        ui.ButtonSet.OK_CANCEL
    );
    if (res.getSelectedButton() === ui.Button.OK) {
        const key = String(res.getResponseText() || "").trim();
        if (key) {
            PropertiesService.getScriptProperties().setProperty("GEMINI_API_KEY", key);
            ui.alert("Berhasil! GEMINI_API_KEY telah disimpan di Script Properties.");
        }
    }
}

function notifyAppOnSheetChange() {
    bumpDataVersion();
    try {
        UrlFetchApp.fetch("https://ntfy.sh/" + PUSH_TOPIC, {
            method: "post",
            payload: "SHEET_CHANGED_" + new Date().getTime(),
            muteHttpExceptions: true
        });
    } catch (err) { }
}

// =======================================================
// 5. ENDPOINT GET & POST UTAMA (SINKRON DENGAN INDEX.HTML)
// =======================================================
const EXPECTED_APP_TOKEN = "obe_sec_8f92a1c4e7b3d605";

function doGet(e) {
    try {
        const reqToken = (e && e.parameter && e.parameter.token) ? String(e.parameter.token).trim() : "";
        if (reqToken !== EXPECTED_APP_TOKEN) {
            return jsonResponse({ status: "UNAUTHORIZED", message: "Token akses tidak valid" });
        }

        if (e && e.parameter && e.parameter.action === "save_order" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const ord = JSON.parse(e.parameter.data);
                res = simpanKeSheetPesanan(ord);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "ORDER_SAVED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "ORDER_SAVED" });
        }

        if (e && e.parameter && e.parameter.action === "save_sempol" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const smp = JSON.parse(e.parameter.data);
                res = simpanKeSheetSempol(smp);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "SEMPOL_SAVED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "SEMPOL_SAVED" });
        }

        if (e && e.parameter && e.parameter.action === "delete_order" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const ord = JSON.parse(e.parameter.data);
                res = hapusTransaksiPesanan(ord);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "DELETED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "NOT_FOUND" });
        }

        if (e && e.parameter && e.parameter.action === "update_order_payment" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const ord = JSON.parse(e.parameter.data);
                res = ubahMetodeBayarPesanan(ord);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "UPDATED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "NOT_FOUND" });
        }

        if (e && e.parameter && e.parameter.action === "delete_sempol" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const smp = JSON.parse(e.parameter.data);
                res = hapusTransaksiSempol(smp);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "DELETED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "NOT_FOUND" });
        }

        if (e && e.parameter && e.parameter.action === "update_sempol_payment" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const smp = JSON.parse(e.parameter.data);
                res = ubahMetodeBayarSempol(smp);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "UPDATED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "NOT_FOUND" });
        }

        if (e && e.parameter && e.parameter.action === "save_stok" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            if (!hasLock) {
                return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
            }
            let res = null;
            try {
                const stok = JSON.parse(e.parameter.data);
                res = simpanStokHarian(stok);
            } finally {
                lock.releaseLock();
            }
            if (res && res.status === "STOK_SAVED") {
                notifyAppOnSheetChange();
            }
            return jsonResponse(res || { status: "INVALID" });
        }

        if (e && e.parameter && e.parameter.action === "version") {
            return jsonResponse({ status: "OK", version: getDataVersion() });
        }

        if (e && e.parameter && e.parameter.action === "archive_old_months") {
            const archRes = arsipkanBulanLama();
            return jsonResponse(archRes);
        }

        // Tentukan rentang pembacaan: month=YYYY-MM | from+to | days=N | all=1 (default semua)
        const p = (e && e.parameter) ? e.parameter : {};
        const reqMonth = String(p.month || "").trim();
        const reqFrom = normalizeDateStr(p.from || "");
        const reqTo = normalizeDateStr(p.to || "");
        const reqDays = parseInt(p.days || "0", 10);
        const reqAll = String(p.all || "") === "1";
        const todayWIB = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
        const currentMonth = todayWIB.slice(0, 7);

        let filterFrom = "";
        let filterTo = "";
        let rangeMode = "all";
        let cacheKeySuffix = "ALL";
        let isPartial = false;

        if (!reqAll && /^\d{4}-\d{2}$/.test(reqMonth)) {
            const mr = getMonthRange(reqMonth);
            if (mr) {
                filterFrom = mr.from;
                filterTo = mr.to;
                rangeMode = "month";
                cacheKeySuffix = "M_" + reqMonth;
                isPartial = true;
            }
        } else if (!reqAll && reqFrom && reqTo) {
            filterFrom = reqFrom <= reqTo ? reqFrom : reqTo;
            filterTo = reqFrom <= reqTo ? reqTo : reqFrom;
            rangeMode = "range";
            cacheKeySuffix = "R_" + filterFrom + "_" + filterTo;
            isPartial = true;
        } else if (!reqAll && reqDays > 0 && isFinite(reqDays)) {
            const base = new Date(todayWIB + "T12:00:00Z");
            base.setUTCDate(base.getUTCDate() - (reqDays - 1));
            filterFrom = Utilities.formatDate(base, "UTC", "yyyy-MM-dd");
            filterTo = todayWIB;
            rangeMode = "days";
            cacheKeySuffix = "D_" + reqDays + "_" + todayWIB;
            isPartial = true;
        }

        const dataVer = getDataVersion();
        const cacheKey = "LIST_" + cacheKeySuffix + "_v" + dataVer;
        const cachedJson = getChunkedCache(cacheKey);
        if (cachedJson) {
            return ContentService.createTextOutput(cachedJson).setMimeType(ContentService.MimeType.JSON);
        }

        const dateCache = {};
        const fromMonth = filterFrom ? filterFrom.slice(0, 7) : "";
        const toMonth = filterTo ? filterTo.slice(0, 7) : "";
        const needActive = (!isPartial || !toMonth || toMonth >= currentMonth);

        let items = [];
        let orders = [];
        let sempol = [];
        const dailyStocks = {};

        // A. Baca tab arsip hanya jika rentang menyentuh bulan < currentMonth
        const archSheets = listArchiveSheetsSorted();
        for (let a = 0; a < archSheets.length; a++) {
            const arch = archSheets[a];
            if (fromMonth && arch.monthKey < fromMonth) continue;
            if (toMonth && arch.monthKey > toMonth) continue;
            const s = arch.sheet;
            const dLog = getArchiveBlockData(s, ARCHIVE_BLOCKS.log);
            if (dLog.dispRows.length) {
                items = items.concat(parseLogRows(dLog.dispRows, dLog.notes, dateCache, filterFrom, filterTo));
            }
            const dOrd = getArchiveBlockData(s, ARCHIVE_BLOCKS.order);
            if (dOrd.dispRows.length) {
                orders = orders.concat(parseOrderRows(dOrd.dispRows, dOrd.notes, getOrderColumnIndexes(ORDER_HEADERS), dateCache, filterFrom, filterTo));
            }
            const dSmp = getArchiveBlockData(s, ARCHIVE_BLOCKS.sempol);
            if (dSmp.dispRows.length) {
                sempol = sempol.concat(parseSempolRows(dSmp.dispRows, dSmp.notes, SEMPOL_HEADERS.length - 1, dateCache, filterFrom, filterTo));
            }
            const dStk = getArchiveBlockData(s, ARCHIVE_BLOCKS.stok);
            if (dStk.dispRows.length) {
                parseStokRowsIntoMap(dStk.dispRows, dailyStocks, dateCache, filterFrom, filterTo);
            }
        }

        // B. Baca sheet aktif (getDisplayValues() + getNotes() saja — tanpa double-read getValues()!)
        if (needActive) {
            const sheet = getOrInitSheet();
            const orderSheet = getOrInitOrderSheet();
            const sempolSheet = getOrInitSempolSheet();
            const stokSheet = getOrInitStokSheet();

            const lastRow = sheet.getLastRow();
            if (lastRow > 1) {
                const dispValues = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
                const itemNotes = sheet.getRange(2, 2, lastRow - 1, 1).getNotes();
                items = items.concat(parseLogRows(dispValues, itemNotes, dateCache, filterFrom, filterTo));
            }

            const lastOrderRow = orderSheet.getLastRow();
            if (lastOrderRow > 1) {
                const lastOrderCol = orderSheet.getLastColumn();
                const readCols = Math.max(lastOrderCol, ORDER_HEADERS.length);
                const headerVals = orderSheet.getRange(1, 1, 1, readCols).getDisplayValues()[0];
                const dispOrders = orderSheet.getRange(2, 1, lastOrderRow - 1, readCols).getDisplayValues();
                const orderNotes = orderSheet.getRange(2, 2, lastOrderRow - 1, 1).getNotes();
                orders = orders.concat(parseOrderRows(dispOrders, orderNotes, getOrderColumnIndexes(headerVals), dateCache, filterFrom, filterTo));
            }

            const lastSempolRow = sempolSheet.getLastRow();
            if (lastSempolRow > 1) {
                const lastSempolCol = sempolSheet.getLastColumn();
                const readSempolCols = Math.max(lastSempolCol, SEMPOL_HEADERS.length);
                const sempolHeaderVals = sempolSheet.getRange(1, 1, 1, readSempolCols).getDisplayValues()[0];
                let sempolPayIdx = -1;
                for (let c = 0; c < sempolHeaderVals.length; c++) {
                    const h = String(sempolHeaderVals[c] || "").trim().toLowerCase();
                    if (h.includes("metode") || h.includes("pembayaran") || h.includes("qris")) {
                        sempolPayIdx = c;
                        break;
                    }
                }
                const dispSempol = sempolSheet.getRange(2, 1, lastSempolRow - 1, readSempolCols).getDisplayValues();
                const sempolNotes = sempolSheet.getRange(2, 2, lastSempolRow - 1, 1).getNotes();
                sempol = sempol.concat(parseSempolRows(dispSempol, sempolNotes, sempolPayIdx, dateCache, filterFrom, filterTo));
            }

            const lastStokRow = stokSheet.getLastRow();
            if (lastStokRow > 1) {
                const dispStok = stokSheet.getRange(2, 1, lastStokRow - 1, STOK_HEADERS.length).getDisplayValues();
                parseStokRowsIntoMap(dispStok, dailyStocks, dateCache, filterFrom, filterTo);
            }
        }

        const customerCounts = {};
        for (let i = 0; i < orders.length; i++) {
            const d = orders[i].date;
            if (d) customerCounts[d] = (customerCounts[d] || 0) + 1;
        }
        const sempolCustomerCounts = {};
        const sempolSoldCounts = {};
        for (let i = 0; i < sempol.length; i++) {
            const d = sempol[i].date;
            if (d) {
                sempolCustomerCounts[d] = (sempolCustomerCounts[d] || 0) + 1;
                sempolSoldCounts[d] = (sempolSoldCounts[d] || 0) + Number(sempol[i].qty || 0);
            }
        }

        const responsePayload = {
            status: "OK",
            version: dataVer,
            range: {
                mode: rangeMode,
                month: rangeMode === "month" ? reqMonth : "",
                from: filterFrom,
                to: filterTo,
                isPartial: isPartial
            },
            items: items,
            orders: orders,
            customerCounts: customerCounts,
            sempol: sempol,
            sempolCustomerCounts: sempolCustomerCounts,
            sempolSoldCounts: sempolSoldCounts,
            dailyStocks: dailyStocks
        };
        const outJson = JSON.stringify(responsePayload);
        putChunkedCache(cacheKey, outJson, 300);
        return ContentService.createTextOutput(outJson).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
        return jsonResponse({
            status: "ERROR",
            message: err.toString(),
            items: [],
            orders: [],
            customerCounts: {},
            sempol: [],
            sempolCustomerCounts: {},
            sempolSoldCounts: {},
            dailyStocks: {}
        });
    }
}

function doPost(e) {
    const payload = JSON.parse(e.postData.contents);
    if (String(payload.appToken || "").trim() !== EXPECTED_APP_TOKEN) {
        return jsonResponse({ status: "UNAUTHORIZED", message: "Token akses tidak valid" });
    }
    const action = payload.action;

    if (action === "scan_nota") {
        const scanRes = scanNotaWithGemini(payload.photoBase64);
        return jsonResponse(scanRes);
    }

    const lock = LockService.getScriptLock();
    const hasLock = lock.tryLock(15000);
    if (!hasLock) {
        return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
    }
    let responseObj = { status: "UNKNOWN_ACTION" };
    let shouldNotify = false;
    try {
        // 1. Hapus / Undo Penjualan Sempol Terakhir -> Sheet "Sempol"
        if (action === "delete_sempol" && (payload.sempol || payload.sempolData || payload.item)) {
            const res = hapusTransaksiSempol(payload.sempol || payload.sempolData || payload.item);
            responseObj = res || { status: "NOT_FOUND" };
            shouldNotify = (responseObj.status === "DELETED");
        }
        // 1b. Hapus / Undo Pesanan Ayam Terakhir -> Sheet "Ayam"
        else if (action === "delete_order" && (payload.order || payload.orderData || payload.item)) {
            const res = hapusTransaksiPesanan(payload.order || payload.orderData || payload.item);
            responseObj = res || { status: "NOT_FOUND" };
            shouldNotify = (responseObj.status === "DELETED");
        }
        // 1c. Ubah Metode Bayar Pesanan Ayam (Tunai <-> QRIS) -> Sheet "Ayam"
        else if (action === "update_order_payment" && (payload.order || payload.orderData || payload.item)) {
            const res = ubahMetodeBayarPesanan(payload.order || payload.orderData || payload.item);
            responseObj = res || { status: "NOT_FOUND" };
            shouldNotify = (responseObj.status === "UPDATED");
        }
        // 1d. Ubah Metode Bayar Penjualan Sempol (Tunai <-> QRIS) -> Sheet "Sempol"
        else if (action === "update_sempol_payment" && (payload.sempol || payload.sempolData || payload.item)) {
            const res = ubahMetodeBayarSempol(payload.sempol || payload.sempolData || payload.item);
            responseObj = res || { status: "NOT_FOUND" };
            shouldNotify = (responseObj.status === "UPDATED");
        }
        // 1e. Simpan / Update Stok Awal Harian -> Sheet "Stok_Harian"
        else if (action === "save_stok" && (payload.stok || payload.data || payload.item)) {
            const res = simpanStokHarian(payload.stok || payload.data || payload.item);
            responseObj = res || { status: "INVALID" };
            shouldNotify = (responseObj.status === "STOK_SAVED");
        }
        // 2. Simpan Penjualan Sempol -> Sheet "Sempol"
        else if (action === "save_sempol" || payload.sheetName === "Sempol" || payload.sempol || payload.sempolData) {
            const smpObj = payload.sempol || payload.sempolData || payload.order || payload.item;
            if (smpObj) {
                const res = simpanKeSheetSempol(smpObj);
                responseObj = res || { status: "SEMPOL_SAVED" };
                shouldNotify = (responseObj.status === "SEMPOL_SAVED");
            }
        }
        // 3. Simpan Pesanan Ayam -> Sheet "Ayam"
        else if ((action === "save_order" || action === "save_ayam" || payload.sheetName === "Ayam" || payload.sheetName === "Pesanan") && (payload.order || payload.orderData)) {
            const res = simpanKeSheetPesanan(payload.order || payload.orderData);
            responseObj = res || { status: "ORDER_SAVED" };
            shouldNotify = (responseObj.status === "ORDER_SAVED");
        }
        else if (action === "save" && payload.orderData) {
            const res = simpanKeSheetPesanan(payload.orderData);
            responseObj = res || { status: "ORDER_SAVED" };
            shouldNotify = (responseObj.status === "ORDER_SAVED");
        }
        // 4. Simpan Catatan Keuangan -> Sheet "Log_Transaksi"
        else if (action === "save") {
            const res = simpanKeLogTransaksi(payload);
            responseObj = res || { status: "OK" };
            shouldNotify = Boolean(responseObj.saved && responseObj.saved > 0);
        }
        // 5. Hapus Catatan Keuangan -> Sheet "Log_Transaksi" (atau Tab Arsip Hybrid)
        else if (action === "delete" && payload.item) {
            const target = payload.item;
            const targetId = String(target.id || "").trim();
            const targetDate = normalizeDateStr(target.date);
            const tMonth = targetDate ? targetDate.slice(0, 7) : "";
            const targetTime = String(target.time || "").replace(/^'+/, "").trim();
            const targetDesc = String(target.desc || "").trim().toLowerCase();
            const targetAmt = Number(String(target.amount).replace(/\D/g, ""));
            responseObj = { status: "NOT_FOUND" };

            if (tMonth && isMonthArchived(tMonth)) {
                const archRes = archiveDeleteLogInSheet(findArchiveSheet(tMonth), target);
                if (archRes.status === "DELETED") {
                    const cache = CacheService.getScriptCache();
                    if (cache && targetId) cache.remove("TRX_" + targetId);
                    responseObj = archRes;
                    shouldNotify = true;
                }
            }

            if (responseObj.status !== "DELETED") {
                const sheet = getOrInitSheet();
                const lr = sheet.getLastRow();
                if (lr > 1) {
                    const dispVals = sheet.getRange(2, 1, lr - 1, 7).getDisplayValues();
                    const itemNotes = sheet.getRange(2, 2, lr - 1, 1).getNotes();
                    if (targetId) {
                        for (let i = dispVals.length - 1; i >= 0; i--) {
                            if (isLogSummaryRow(null, dispVals[i])) continue;
                            const rowId = (itemNotes[i] && itemNotes[i][0]) ? String(itemNotes[i][0]).trim() : "";
                            if (rowId && rowId === targetId) {
                                safeDeleteSingleRow(sheet, i + 2, 8);
                                rapikanJedaHarianLog(sheet);
                                const cache = CacheService.getScriptCache();
                                if (cache) cache.remove("TRX_" + targetId);
                                SpreadsheetApp.flush();
                                responseObj = { status: "DELETED", row: i + 2 };
                                shouldNotify = true;
                                break;
                            }
                        }
                    } else {
                        for (let i = dispVals.length - 1; i >= 0; i--) {
                            if (isLogSummaryRow(null, dispVals[i])) continue;
                            const rDate = normalizeDateStr(dispVals[i][0]);
                            const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").trim();
                            const rDesc = String(dispVals[i][3] || "").trim().toLowerCase();
                            const rAmt = Number(String(dispVals[i][5]).replace(/\D/g, ""));
                            const dateMatch = (!targetDate || rDate === targetDate);
                            const timeMatch = (!targetTime || !rTime || rTime === targetTime);
                            if (rDesc === targetDesc && rAmt === targetAmt && dateMatch && timeMatch) {
                                safeDeleteSingleRow(sheet, i + 2, 8);
                                rapikanJedaHarianLog(sheet);
                                SpreadsheetApp.flush();
                                responseObj = { status: "DELETED", row: i + 2 };
                                shouldNotify = true;
                                break;
                            }
                        }
                    }
                }
            }

            if (responseObj.status !== "DELETED" && targetId) {
                const archSheets = listArchiveSheetsSorted();
                for (let i = archSheets.length - 1; i >= 0; i--) {
                    if (archSheets[i].monthKey === tMonth) continue;
                    const archRes = archiveDeleteLogInSheet(archSheets[i].sheet, target);
                    if (archRes.status === "DELETED") {
                        const cache = CacheService.getScriptCache();
                        if (cache) cache.remove("TRX_" + targetId);
                        responseObj = archRes;
                        shouldNotify = true;
                        break;
                    }
                }
            }
        }
        // 6. Update / Edit Catatan Keuangan -> Sheet "Log_Transaksi" (atau Tab Arsip Hybrid)
        else if (action === "update" && payload.oldItem && payload.newItem) {
            const oldIt = payload.oldItem;
            const newIt = payload.newItem;
            const targetId = String(oldIt.id || newIt.id || "").trim();
            const oldDate = normalizeDateStr(oldIt.date);
            const tMonth = oldDate ? oldDate.slice(0, 7) : "";
            const oldTime = String(oldIt.time || "").replace(/^'+/, "").trim();
            const oldDesc = String(oldIt.desc || "").trim().toLowerCase();
            const oldAmt = Number(String(oldIt.amount).replace(/\D/g, ""));
            responseObj = { status: "NOT_FOUND" };

            if (tMonth && isMonthArchived(tMonth)) {
                const archRes = archiveUpdateLogInSheet(findArchiveSheet(tMonth), oldIt, newIt);
                if (archRes.status === "UPDATED") {
                    responseObj = archRes;
                    shouldNotify = true;
                }
            }

            if (responseObj.status !== "UPDATED") {
                const sheet = getOrInitSheet();
                const lr = sheet.getLastRow();
                if (lr > 1) {
                    const dispVals = sheet.getRange(2, 1, lr - 1, 7).getDisplayValues();
                    const itemNotes = sheet.getRange(2, 2, lr - 1, 1).getNotes();
                    if (targetId) {
                        for (let i = dispVals.length - 1; i >= 0; i--) {
                            if (isLogSummaryRow(null, dispVals[i])) continue;
                            const rowId = (itemNotes[i] && itemNotes[i][0]) ? String(itemNotes[i][0]).trim() : "";
                            if (rowId && rowId === targetId) {
                                if (newIt.type) sheet.getRange(i + 2, 3).setValue(String(newIt.type).trim().toUpperCase());
                                sheet.getRange(i + 2, 4).setValue(sanitizeSpreadsheetText(newIt.desc));
                                sheet.getRange(i + 2, 5).setValue(sanitizeSpreadsheetText(newIt.weight || ""));
                                sheet.getRange(i + 2, 6).setValue(Number(newIt.amount));
                                rapikanJedaHarianLog(sheet);
                                SpreadsheetApp.flush();
                                responseObj = { status: "UPDATED", row: i + 2 };
                                shouldNotify = true;
                                break;
                            }
                        }
                    } else {
                        for (let i = dispVals.length - 1; i >= 0; i--) {
                            if (isLogSummaryRow(null, dispVals[i])) continue;
                            const rDate = normalizeDateStr(dispVals[i][0]);
                            const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").trim();
                            const rDesc = String(dispVals[i][3] || "").trim().toLowerCase();
                            const rAmt = Number(String(dispVals[i][5]).replace(/\D/g, ""));
                            const dateMatch = (!oldDate || rDate === oldDate);
                            const timeMatch = (!oldTime || !rTime || rTime === oldTime);
                            if (rDesc === oldDesc && rAmt === oldAmt && dateMatch && timeMatch) {
                                if (newIt.type) sheet.getRange(i + 2, 3).setValue(String(newIt.type).trim().toUpperCase());
                                sheet.getRange(i + 2, 4).setValue(sanitizeSpreadsheetText(newIt.desc));
                                sheet.getRange(i + 2, 5).setValue(sanitizeSpreadsheetText(newIt.weight || ""));
                                sheet.getRange(i + 2, 6).setValue(Number(newIt.amount));
                                rapikanJedaHarianLog(sheet);
                                SpreadsheetApp.flush();
                                responseObj = { status: "UPDATED" };
                                shouldNotify = true;
                                break;
                            }
                        }
                    }
                }
            }

            if (responseObj.status !== "UPDATED" && targetId) {
                const archSheets = listArchiveSheetsSorted();
                for (let i = archSheets.length - 1; i >= 0; i--) {
                    if (archSheets[i].monthKey === tMonth) continue;
                    const archRes = archiveUpdateLogInSheet(archSheets[i].sheet, oldIt, newIt);
                    if (archRes.status === "UPDATED") {
                        responseObj = archRes;
                        shouldNotify = true;
                        break;
                    }
                }
            }
        }
    } catch (err) {
        responseObj = { status: "ERROR", message: err.toString() };
        shouldNotify = false;
    } finally {
        lock.releaseLock();
    }

    if (shouldNotify) {
        notifyAppOnSheetChange();
    }
    return jsonResponse(responseObj);
}

function savePhotoToDrive(base64Data) {
    if (!base64Data || !base64Data.startsWith("data:image")) return "-";
    const props = PropertiesService.getScriptProperties();
    let folder;
    const folderId = props.getProperty("NOTA_FOLDER_ID");
    if (folderId) {
        try {
            folder = DriveApp.getFolderById(folderId);
        } catch (e) { }
    }
    if (!folder) {
        const folders = DriveApp.getFoldersByName(FOLDER_NOTA_NAME);
        folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NOTA_NAME);
        props.setProperty("NOTA_FOLDER_ID", folder.getId());
    }
    const parts = base64Data.split(",");
    const mime = parts[0].match(/:(.*?);/)[1];
    const bytes = Utilities.base64Decode(parts[1]);
    const name = "Nota_OBE_" + Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyyMMdd_HHmmss") + ".jpg";
    const file = folder.createFile(Utilities.newBlob(bytes, mime, name));
    try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) { }
    return file.getUrl();
}

function jsonResponse(obj) {
    return ContentService.createTextOutput(JSON.stringify(obj))
        .setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
    try {
        SpreadsheetApp.getUi()
            .createMenu("Kasir OBE")
            .addItem("Perbarui Format & Warna Tabel (Log, Ayam & Sempol)", "buatHeaderTabel")
            .addItem("Arsipkan Bulan Lama ke Tab Bulanan", "arsipkanBulanLama")
            .addItem("Rapikan Warna & Urutan Tab Arsip", "rapikanTampilanArsip")
            .addItem("Pasang Trigger Arsip Otomatis (Tgl 1)", "pasangTriggerArsipBulanan")
            .addItem("Setel GEMINI_API_KEY (Scan Nota AI)", "setelGeminiApiKeyDialog")
            .addToUi();
    } catch (e) { }
}