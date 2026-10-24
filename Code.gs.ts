const FOLDER_NOTA_NAME = "Nota_Belanja_Kasir_OBE";
const PUSH_TOPIC = "geprek_sync_AKfycbxcujp0SqlErsNDAs9V";
const TIMEZONE_WIB = "Asia/Jakarta";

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
    "+ Sambel",
    "+ Nasi Putih",
    "Total Porsi",
    "Total Bayar (Rp)",
    "Total Harian (Rp)"
];

function buatHeaderTabel() {
    const sheet = getOrInitSheet();
    const orderSheet = getOrInitOrderSheet();
    rapikanJedaHarianLog(sheet);
    rapikanJedaHarianPesanan(orderSheet);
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
    let sheet = ss.getSheetByName("Pesanan");
    if (!sheet) sheet = ss.insertSheet("Pesanan");

    if (sheet.getLastRow() === 0) {
        sheet.appendRow(ORDER_HEADERS);
        formatOrderHeaderStyle(sheet);
    } else {
        const firstCell = String(sheet.getRange(1, 1).getDisplayValue()).trim();
        const lastCol = sheet.getLastColumn();
        if (firstCell !== ORDER_HEADERS[0] || lastCol < ORDER_HEADERS.length) {
            if (firstCell !== ORDER_HEADERS[0]) sheet.insertRowBefore(1);
            sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
            formatOrderHeaderStyle(sheet);
        }
    }
    return sheet;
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

function applyOrderYellowConditionalFormatting(sheet) {
    try {
        const rules = sheet.getConditionalFormatRules() || [];
        const hasRule = rules.some(r => {
            const cond = r.getBooleanCondition();
            return cond && cond.getCriteriaType() === SpreadsheetApp.BooleanCriteria.NUMBER_GREATER_THAN_OR_EQUAL_TO;
        });
        if (!hasRule) {
            const range = sheet.getRange("D2:L");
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

function sanitizeSpreadsheetText(val) {
    if (val === null || val === undefined) return "";
    const str = String(val).trim();
    if (/^[=+\-@]/.test(str)) {
        return "'" + str;
    }
    return str;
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
        if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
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

        // Jeda baris kosong berwarna setiap ganti hari / akhir tanggal (HANYA ANTAR TANGGAL)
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
        sheet.deleteRows(targetLastRow + 1, lastRow - targetLastRow);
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

function formatSingleOrderRow(sheet, rowIdx, itemNums, isFirstRowOfDay) {
    const rowRange = sheet.getRange(rowIdx, 1, 1, 14);
    const rowAlign = ["center", "center", "left", "center", "center", "center", "center", "center", "center", "center", "center", "center", "right", "right"];
    const rowFormat = ["@", "@", "@", "0", "0", "0", "0", "0", "0", "0", "0", "0", "#,##0", "#,##0"];
    const bgRow = new Array(14).fill("#FFFFFF");
    const fwRow = new Array(14).fill("normal");
    const fcRow = new Array(14).fill("#18181B");

    if (isFirstRowOfDay) {
        bgRow[13] = "#DCFCE7";
        fwRow[13] = "bold";
        fcRow[13] = "#14532D";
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

function rapikanJedaHarianPesanan(orderSheet) {
    const lastRow = orderSheet.getLastRow();
    const lastCol = orderSheet.getLastColumn();

    if (lastRow <= 1) {
        formatOrderHeaderStyle(orderSheet);
        return;
    }

    if (lastCol > ORDER_HEADERS.length) {
        try {
            orderSheet.deleteColumns(ORDER_HEADERS.length + 1, lastCol - ORDER_HEADERS.length);
        } catch (delErr) {
            orderSheet.getRange(1, ORDER_HEADERS.length + 1, orderSheet.getMaxRows(), lastCol - ORDER_HEADERS.length)
                .clearContent()
                .clearFormat();
        }
    }

    const maxReadCols = Math.max(lastCol, 18);
    const headerRow = orderSheet.getRange(1, 1, 1, maxReadCols).getDisplayValues()[0];

    const colsNasiKrispy = [];
    const colsNasiBawang = [];
    let idxAkg = -1;
    let idxAbg = -1;
    let idxAku = -1;
    let idxAbu = -1;
    let idxSmb = -1;
    let idxNsp = -1;
    let idxTpr = -1;
    let idxTby = -1;

    for (let c = 0; c < headerRow.length; c++) {
        const h = String(headerRow[c] || "").trim().toLowerCase();
        if (!h) continue;

        if (h.includes("nasi") && h.includes("krispy")) {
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
            } else if (h.includes("sambel") || h.includes("sambal")) {
                idxSmb = c;
            } else if (h.includes("total porsi") || h.includes("jumlah porsi") || (h.includes("porsi") && !h.includes("nasi"))) {
                idxTpr = c;
            } else if (h.includes("total bayar") || h.includes("total harga") || h.includes("total nominal") || (h.includes("bayar") && !h.includes("harian"))) {
                idxTby = c;
            }
        }
    }

    const isLegacy15 = (colsNasiKrispy.length >= 2 || colsNasiBawang.length >= 2 || lastCol >= 15);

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
        let valSmb = idxSmb >= 0 ? (Number(String(dispOrders[i][idxSmb]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][9]).replace(/\D/g, "")) || 0);
        let valNsp = idxNsp >= 0 ? (Number(String(dispOrders[i][idxNsp]).replace(/\D/g, "")) || 0) : (Number(String(dispOrders[i][10]).replace(/\D/g, "")) || 0);

        // Koreksi otomatis jika skrip lama salah menempatkan menu ayam ke kolom lain:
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
        const calcPrice = (valNk * 10000) + (valNb * 10000) + (valAkg * 8000) + (valAbg * 8000) + (valAku * 7000) + (valAbu * 7000) + (valSmb * 1000) + (valNsp * 3000);
        if (valTby === 0 && calcPrice > 0) valTby = calcPrice;

        const nums = [valNk, valNb, valAkg, valAbg, valAku, valAbu, valSmb, valNsp, valTpr, valTby];
        const noteId = (notesRange[i] && notesRange[i][0]) ? String(notesRange[i][0]).trim() : "";

        cleanOrders.push({
            date: oDate,
            time: String(dispOrders[i][1] || "").replace(/^'+/, "").trim(),
            summary: oSummary,
            nums: nums,
            noteId: noteId
        });
    }

    formatOrderHeaderStyle(orderSheet);

    if (cleanOrders.length === 0) {
        if (lastRow > 1) orderSheet.deleteRows(2, lastRow - 1);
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
        "center", "right", "right"
    ];
    const rowFormat = [
        "@", "@", "@",
        "0", "0", "0", "0",
        "0", "0", "0", "0",
        "0", "#,##0", "#,##0"
    ];

    for (let g = 0; g < dateOrder.length; g++) {
        const dKey = dateOrder[g];
        const groupOrders = groupsMap[dKey];
        let totalPemasukanHarian = 0;

        for (let j = 0; j < groupOrders.length; j++) {
            totalPemasukanHarian += Number(groupOrders[j].nums[9]) || 0;
        }

        for (let j = 0; j < groupOrders.length; j++) {
            const ord = groupOrders[j];
            const dailyTotalVal = (j === 0) ? totalPemasukanHarian : "";

            outRows.push([
                "'" + dKey,
                "'" + ord.time,
                ord.summary,
                ord.nums[0], ord.nums[1], ord.nums[2], ord.nums[3],
                ord.nums[4], ord.nums[5], ord.nums[6], ord.nums[7],
                ord.nums[8], ord.nums[9],
                dailyTotalVal
            ]);
            notesMatrix.push(ord.noteId || "");

            const rowBg = new Array(14).fill("#FFFFFF");
            const rowFw = new Array(14).fill("normal");
            const rowFc = new Array(14).fill("#18181B");

            if (j === 0) {
                rowBg[13] = "#DCFCE7";
                rowFw[13] = "bold";
                rowFc[13] = "#14532D";
            }

            for (let c = 0; c < 9; c++) {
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

        // Jeda baris kosong penanda ganti tanggal berwarna hijau muda (#DCFCE7) HANYA ANTAR TANGGAL
        if (g < dateOrder.length - 1) {
            outRows.push(new Array(14).fill(""));
            notesMatrix.push("");
            bgRows.push(new Array(14).fill("#DCFCE7"));
            fontWeights.push(new Array(14).fill("normal"));
            fontColors.push(new Array(14).fill("#18181B"));
            hAligns.push(rowAlign);
            numFormats.push(new Array(14).fill("@"));
        }
    }

    const targetLastRow = 1 + outRows.length;
    if (lastRow > targetLastRow) {
        orderSheet.deleteRows(targetLastRow + 1, lastRow - targetLastRow);
    }

    const range = orderSheet.getRange(2, 1, outRows.length, 14);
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

    notifyAppOnSheetChange();
}

function notifyAppOnSheetChange() {
    try {
        UrlFetchApp.fetch("https://ntfy.sh/" + PUSH_TOPIC, {
            method: "post",
            payload: "SHEET_CHANGED_" + new Date().getTime(),
            muteHttpExceptions: true
        });
    } catch (err) { }
}

function simpanKeSheetPesanan(ord) {
    const orderId = String(ord.id || ord.orderId || "").trim();
    const cache = CacheService.getScriptCache();

    // 1. Cek duplikasi dengan ScriptCache (Sangat cepat ~2ms)
    if (orderId && cache) {
        if (cache.get("ORD_" + orderId)) {
            return { status: "ALREADY_SAVED", id: orderId };
        }
    }

    const orderSheet = getOrInitOrderSheet();
    const lastRow = orderSheet.getLastRow();
    const lastCol = orderSheet.getLastColumn();

    if (lastCol > ORDER_HEADERS.length) {
        try {
            orderSheet.deleteColumns(ORDER_HEADERS.length + 1, lastCol - ORDER_HEADERS.length);
        } catch (delErr) {
            rapikanJedaHarianPesanan(orderSheet);
        }
    }

    // 2. Cek duplikasi dengan membaca 25 baris terakhir di sheet (Pengecekan fisik anti-double)
    if (orderId && lastRow > 1) {
        const checkCount = Math.min(25, lastRow - 1);
        const notes = orderSheet.getRange(lastRow - checkCount + 1, 2, checkCount, 1).getNotes();
        for (let r = 0; r < notes.length; r++) {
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
    let oSummary = sanitizeSpreadsheetText(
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
    const smb = Number(ord.extra_sambel || 0);
    const nsp = Number(ord.nasi_putih || 0);
    const tpr = Number(ord.totalPorsi || 0) || (nasiKrispy + nasiBawang + akg + abg + aku + abu);
    const tby = Number(ord.totalPrice || 0);
    const itemNums = [nasiKrispy, nasiBawang, akg, abg, aku, abu, smb, nsp, tpr];

    // Temukan baris pesanan terakhir yang valid (dalam 1 kali batch read)
    let lastOrderDate = "";
    let lastOrderRowIdx = -1;
    let firstRowOfToday = -1;
    let currentDailyTotal = 0;

    if (lastRow > 1) {
        const readRows = Math.min(lastRow - 1, 50);
        const startR = lastRow - readRows + 1;
        const dispData = orderSheet.getRange(startR, 1, readRows, 14).getDisplayValues();

        for (let k = dispData.length - 1; k >= 0; k--) {
            const cellDate = normalizeDateStr(dispData[k][0]);
            const cellSummary = String(dispData[k][2] || "").trim();
            if (cellDate && cellSummary && !isOrderSummaryRow([cellDate], [cellDate, "", cellSummary])) {
                if (!lastOrderDate) {
                    lastOrderDate = cellDate;
                    lastOrderRowIdx = startR + k;
                }
                if (cellDate === oDate) {
                    firstRowOfToday = startR + k;
                    const totVal = Number(String(dispData[k][13] || "").replace(/\D/g, "")) || 0;
                    if (totVal > 0 && currentDailyTotal === 0) {
                        currentDailyTotal = totVal;
                    }
                } else if (cellDate !== oDate && firstRowOfToday > 0) {
                    break;
                }
            }
        }
    }

    const isSameDay = (lastOrderDate === oDate && lastOrderRowIdx > 0);

    if (isSameDay) {
        // Tentukan letak baris baru untuk pesanan berikutnya di hari yang sama:
        // Selalu taruh langsung di bawah baris pesanan terakhir hari ini
        const nextRowIdx = lastOrderRowIdx + 1;
        const newRowRange = orderSheet.getRange(nextRowIdx, 1, 1, 14);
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
            smb,
            nsp,
            tpr,
            tby,
            ""
        ]]);

        if (orderId) {
            orderSheet.getRange(nextRowIdx, 2).setNote(orderId);
            if (cache) cache.put("ORD_" + orderId, "1", 21600);
        }

        // Format baris ini sebagai baris pesanan normal (background putih, item kuning, BUKAN hijau)
        formatSingleOrderRow(orderSheet, nextRowIdx, itemNums, false);

        // Perbarui sel Total Harian pada baris pertama hari ini
        if (firstRowOfToday > 0) {
            orderSheet.getRange(firstRowOfToday, 14).setValue(currentDailyTotal + tby);
        }

        return { status: "ORDER_SAVED", id: orderId };
    }

    // ==========================================
    // JIKA GANTI TANGGAL / HARI BARU:
    // ==========================================
    if (lastOrderRowIdx > 1) {
        // Pulihkan background baris pesanan kemarin yang sempat terwarnai hijau oleh skrip lama
        const prevBg = String(orderSheet.getRange(lastOrderRowIdx, 1).getBackground() || "").toUpperCase();
        if (prevBg === "#DCFCE7") {
            orderSheet.getRange(lastOrderRowIdx, 1, 1, 3).setBackground("#FFFFFF");
            orderSheet.getRange(lastOrderRowIdx, 13, 1, 1).setBackground("#FFFFFF");
            const prevNums = orderSheet.getRange(lastOrderRowIdx, 4, 1, 9).getValues()[0];
            for (let c = 0; c < 9; c++) {
                const v = Number(prevNums[c]) || 0;
                orderSheet.getRange(lastOrderRowIdx, 4 + c).setBackground(v >= 1 ? "#FEF08A" : "#FFFFFF");
            }
        }
    }

    // Tentukan posisi baris pembatas hijau
    const candDivIdx = (lastOrderRowIdx > 0) ? (lastOrderRowIdx + 1) : 2;
    let divIdx = candDivIdx;
    let newRowIdx = candDivIdx + 1;

    if (lastOrderRowIdx > 1) {
        const checkValA = String(orderSheet.getRange(candDivIdx, 1).getDisplayValue() || "").trim();
        const checkValC = String(orderSheet.getRange(candDivIdx, 3).getDisplayValue() || "").trim();
        const checkBg = String(orderSheet.getRange(candDivIdx, 1).getBackground() || "").toUpperCase();
        const hasDivider = (!checkValA && !checkValC && checkBg === "#DCFCE7");

        if (!hasDivider) {
            // Buat baris pembatas kosong warna hijau muda di candDivIdx
            const divRange = orderSheet.getRange(candDivIdx, 1, 1, 14);
            divRange.setValues([new Array(14).fill("")]);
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

    // Tambahkan baris pesanan pertama untuk tanggal baru (DI BAWAH BARIS PEMBATAS BERWARNA HIJAU!)
    const newRowRange = orderSheet.getRange(newRowIdx, 1, 1, 14);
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
        smb,
        nsp,
        tpr,
        tby,
        tby // Baris pertama di tanggal baru: Total Harian = tby!
    ]]);

    if (orderId) {
        orderSheet.getRange(newRowIdx, 2).setNote(orderId);
        if (cache) cache.put("ORD_" + orderId, "1", 21600);
    }

    formatSingleOrderRow(orderSheet, newRowIdx, itemNums, true);

    return { status: "ORDER_SAVED", id: orderId };
}

function doGet(e) {
    try {
        const sheet = getOrInitSheet();
        const orderSheet = getOrInitOrderSheet();

        // Jika pengiriman pesanan dilakukan via parameter GET (cadangan anti-blokir CORS)
        if (e && e.parameter && e.parameter.action === "save_order" && e.parameter.data) {
            const lock = LockService.getScriptLock();
            const hasLock = lock.tryLock(15000);
            try {
                const ord = JSON.parse(e.parameter.data);
                const res = simpanKeSheetPesanan(ord);
                notifyAppOnSheetChange();
                return jsonResponse(res || { status: "ORDER_SAVED" });
            } finally {
                if (hasLock) lock.releaseLock();
            }
        }

        const lastRow = sheet.getLastRow();
        const items = [];
        if (lastRow > 1) {
            const rawValues = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
            const dispValues = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
            for (let i = 0; i < rawValues.length; i++) {
                if (isLogSummaryRow(rawValues[i], dispValues[i])) continue;
                const dateStr = normalizeDateStr(rawValues[i][0] || dispValues[i][0]);
                const descStr = String(dispValues[i][3] || "").trim();
                if (!dateStr && !descStr) continue;
                items.push({
                    date: dateStr,
                    time: String(dispValues[i][1] || "").replace(/^'+/, "").trim(),
                    type: String(dispValues[i][2] || "KELUAR").trim().toUpperCase(),
                    desc: descStr,
                    weight: String(dispValues[i][4] || "").trim(),
                    amount: Number(String(dispValues[i][5]).replace(/\D/g, "")) || 0,
                    nota: String(dispValues[i][6] || "-")
                });
            }
        }

        const lastOrderRow = orderSheet.getLastRow();
        const lastOrderCol = orderSheet.getLastColumn();
        const orders = [];
        const customerCounts = {};

        if (lastOrderRow > 1) {
            const headerVals = orderSheet.getRange(1, 1, 1, Math.max(lastOrderCol, 14)).getDisplayValues()[0];
            let porsiIdx = -1;
            let priceIdx = -1;
            for (let c = 0; c < headerVals.length; c++) {
                const h = String(headerVals[c] || "").trim().toLowerCase();
                if (h.includes("total bayar") || h.includes("total harga") || h.includes("total nominal") || (h.includes("bayar") && !h.includes("harian"))) {
                    priceIdx = c;
                } else if (h.includes("total porsi") || h.includes("jumlah porsi") || (h.includes("porsi") && !h.includes("nasi"))) {
                    porsiIdx = c;
                }
            }
            if (priceIdx === -1) priceIdx = 12; // Kolom M (13)
            if (porsiIdx === -1) porsiIdx = 11; // Kolom L (12)

            const readCols = Math.max(lastOrderCol, priceIdx + 1, porsiIdx + 1, 14);
            const rawOrders = orderSheet.getRange(2, 1, lastOrderRow - 1, readCols).getValues();
            const dispOrders = orderSheet.getRange(2, 1, lastOrderRow - 1, readCols).getDisplayValues();
            const orderNotes = orderSheet.getRange(2, 2, lastOrderRow - 1, 1).getNotes();

            for (let j = 0; j < rawOrders.length; j++) {
                if (isOrderSummaryRow(rawOrders[j], dispOrders[j])) continue;
                const oDate = normalizeDateStr(rawOrders[j][0] || dispOrders[j][0]);
                const oSummary = String(dispOrders[j][2] || "").trim();
                if (!oDate || !oSummary) continue;

                // Hitung setiap baris data pesanan sebagai 1 pelanggan pada tanggal tersebut
                customerCounts[oDate] = (customerCounts[oDate] || 0) + 1;

                let price = Number(String(dispOrders[j][priceIdx] || "").replace(/\D/g, "")) || 0;
                let porsi = Number(String(dispOrders[j][porsiIdx] || "").replace(/\D/g, "")) || 0;

                // Koreksi jika format sheet lama memindahkan kolom
                if (price === 0 && porsi > 1000) {
                    price = porsi;
                    porsi = 1;
                }

                orders.push({
                    id: (orderNotes[j] && orderNotes[j][0]) ? String(orderNotes[j][0]).trim() : "",
                    date: oDate,
                    time: String(dispOrders[j][1] || "").replace(/^'+/, "").trim(),
                    summary: oSummary,
                    totalPorsi: porsi,
                    totalPrice: price
                });
            }
        }

        return jsonResponse({ status: "OK", items: items, orders: orders, customerCounts: customerCounts });
    } catch (err) {
        return jsonResponse({ status: "ERROR", message: err.toString(), items: [], orders: [], customerCounts: {} });
    }
}

function simpanKeLogTransaksi(payload) {
    const sheet = getOrInitSheet();
    const items = payload.items || [];
    if (!items.length) {
        return { status: "OK", saved: 0 };
    }

    let driveUrl = "-";
    if (payload.photoBase64 && payload.photoBase64.startsWith("data:image")) {
        try {
            driveUrl = savePhotoToDrive(payload.photoBase64);
        } catch (e) {
            driveUrl = "-";
        }
    }

    const wibNowDate = Utilities.formatDate(new Date(), TIMEZONE_WIB, "yyyy-MM-dd");
    const wibNowTime = Utilities.formatDate(new Date(), TIMEZONE_WIB, "HH:mm:ss");

    const lastRow = sheet.getLastRow();
    let lastDate = "";
    let firstRowOfToday = -1;
    let currentDailyTotal = 0;
    let lastRowIsDivider = false;

    // 1. BACA DATA DALAM 1 KALI BATCH CALL (Sangat cepat ~20ms, bukan puluhan roundtrip)
    if (lastRow > 1) {
        const readRows = Math.min(lastRow - 1, 50);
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
                if (rDate === wibNowDate) {
                    firstRowOfToday = startR + k;
                    const totVal = Number(String(dispData[k][7] || "").replace(/\D/g, "")) || 0;
                    if (totVal > 0 && currentDailyTotal === 0) {
                        currentDailyTotal = totVal;
                    }
                } else if (rDate !== wibNowDate && firstRowOfToday > 0) {
                    break;
                }
            }
        }
    }

    // 2. SIAPKAN SELURUH BARIS DALAM MEMORI JAVASCRIPT
    const outRows = [];
    const bgRows = [];
    const fwRows = [];
    const fcRows = [];
    const rowHeights = [];

    const defaultAlign = ["center", "center", "center", "left", "center", "right", "center", "right"];
    const defaultFormat = ["@", "@", "@", "@", "@", "#,##0", "@", "#,##0"];
    let runningTotalKeluar = 0;

    for (let i = 0; i < items.length; i++) {
        const item = items[i];
        const itemDate = normalizeDateStr(item.date) || wibNowDate;
        const itemTime = String(item.time || wibNowTime).replace(/^'+/, "").trim();
        const itemType = String(item.type || "KELUAR").toUpperCase();
        const itemDesc = sanitizeSpreadsheetText(item.desc);
        const itemWeight = sanitizeSpreadsheetText(item.weight);
        const itemAmt = Number(item.amount) || 0;
        const itemNota = item.nota ? driveUrl : "-";

        if (itemType === "KELUAR") {
            runningTotalKeluar += itemAmt;
        }

        const isSameDay = (lastDate === itemDate);

        // Jika ganti tanggal dan belum ada pembatas di baris paling bawah, sisipkan 1 baris pembatas
        if (!isSameDay && outRows.length === 0 && lastRow > 1 && !lastRowIsDivider) {
            outRows.push(new Array(8).fill(""));
            bgRows.push(new Array(8).fill("#FEE2E2"));
            fwRows.push(new Array(8).fill("normal"));
            fcRows.push(new Array(8).fill("#18181B"));
            rowHeights.push(24);
            lastRowIsDivider = true;
        }

        const isFirstOfDate = (!isSameDay && (outRows.length === 0 || (outRows.length === 1 && lastRowIsDivider)));
        const dailyTotalVal = isFirstOfDate ? (itemType === "KELUAR" ? itemAmt : 0) : "";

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

    // 3. TULIS SEMUA BARIS SEKALIGUS DALAM 1 BATCH CALL (Selesai dalam ~200ms!)
    const insertStartRow = lastRow + 1;
    const insertRange = sheet.getRange(insertStartRow, 1, outRows.length, 8);

    insertRange.setValues(outRows);
    insertRange.setBackgrounds(bgRows);
    insertRange.setFontWeights(fwRows);
    insertRange.setFontColors(fcRows);
    insertRange.setHorizontalAlignments(new Array(outRows.length).fill(defaultAlign));
    insertRange.setNumberFormats(new Array(outRows.length).fill(defaultFormat));
    insertRange.setBorder(true, true, true, true, true, true, "#E4E4E7", SpreadsheetApp.BorderStyle.SOLID);

    for (let h = 0; h < rowHeights.length; h++) {
        sheet.setRowHeight(insertStartRow + h, rowHeights[h]);
    }

    // Perbarui Total Harian pada baris pertama hari ini jika ada transaksi KELUAR baru pada tanggal yang sama
    if (firstRowOfToday > 0 && runningTotalKeluar > 0 && lastDate === wibNowDate) {
        sheet.getRange(firstRowOfToday, 8).setValue(currentDailyTotal + runningTotalKeluar);
    }

    return { status: "OK", saved: items.length };
}

function doPost(e) {
    const lock = LockService.getScriptLock();
    const hasLock = lock.tryLock(15000);
    if (!hasLock) {
        return jsonResponse({ status: "BUSY", message: "Server sedang sibuk memproses transaksi lain, silakan coba sesaat lagi" });
    }
    try {
        const sheet = getOrInitSheet();
        const payload = JSON.parse(e.postData.contents);
        const action = payload.action;

        // 1. Jika dikirim sebagai save_order -> Masuk ke Sheet "Pesanan"
        if (action === "save_order" && payload.order) {
            const res = simpanKeSheetPesanan(payload.order);
            return jsonResponse(res || { status: "ORDER_SAVED" });
        }

        // 2. Jika dikirim lewat jalur "save" tapi berisi objek orderData -> Masuk ke Sheet "Pesanan"
        if (action === "save" && payload.orderData) {
            const res = simpanKeSheetPesanan(payload.orderData);
            return jsonResponse(res || { status: "ORDER_SAVED" });
        }

        if (action === "save") {
            const res = simpanKeLogTransaksi(payload);
            return jsonResponse(res || { status: "OK" });
        }

        if (action === "delete" && payload.item) {
            const target = payload.item;
            const targetDate = normalizeDateStr(target.date);
            const targetTime = String(target.time || "").replace(/^'+/, "").trim();
            const targetDesc = String(target.desc || "").trim().toLowerCase();
            const targetAmt = Number(String(target.amount).replace(/\D/g, ""));

            const lr = sheet.getLastRow();
            if (lr > 1) {
                const rawVals = sheet.getRange(2, 1, lr - 1, 7).getValues();
                const dispVals = sheet.getRange(2, 1, lr - 1, 7).getDisplayValues();
                for (let i = rawVals.length - 1; i >= 0; i--) {
                    if (isLogSummaryRow(rawVals[i], dispVals[i])) continue;
                    const rDate = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
                    const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").trim();
                    const rDesc = String(dispVals[i][3] || "").trim().toLowerCase();
                    const rAmt = Number(String(dispVals[i][5]).replace(/\D/g, ""));
                    const dateMatch = (!targetDate || rDate === targetDate);
                    const timeMatch = (!targetTime || !rTime || rTime === targetTime);
                    if (rDesc === targetDesc && rAmt === targetAmt && dateMatch && timeMatch) {
                        sheet.deleteRow(i + 2);
                        rapikanJedaHarianLog(sheet);
                        notifyAppOnSheetChange();
                        return jsonResponse({ status: "DELETED", row: i + 2 });
                    }
                }
            }
            return jsonResponse({ status: "NOT_FOUND" });
        }

        if (action === "update" && payload.oldItem && payload.newItem) {
            const oldIt = payload.oldItem;
            const newIt = payload.newItem;
            const oldDate = normalizeDateStr(oldIt.date);
            const oldTime = String(oldIt.time || "").replace(/^'+/, "").trim();
            const oldDesc = String(oldIt.desc || "").trim().toLowerCase();
            const oldAmt = Number(String(oldIt.amount).replace(/\D/g, ""));

            const lr = sheet.getLastRow();
            if (lr > 1) {
                const rawVals = sheet.getRange(2, 1, lr - 1, 7).getValues();
                const dispVals = sheet.getRange(2, 1, lr - 1, 7).getDisplayValues();
                for (let i = rawVals.length - 1; i >= 0; i--) {
                    if (isLogSummaryRow(rawVals[i], dispVals[i])) continue;
                    const rDate = normalizeDateStr(rawVals[i][0] || dispVals[i][0]);
                    const rTime = String(dispVals[i][1] || "").replace(/^'+/, "").trim();
                    const rDesc = String(dispVals[i][3] || "").trim().toLowerCase();
                    const rAmt = Number(String(dispVals[i][5]).replace(/\D/g, ""));
                    const dateMatch = (!oldDate || rDate === oldDate);
                    const timeMatch = (!oldTime || !rTime || rTime === oldTime);
                    if (rDesc === oldDesc && rAmt === oldAmt && dateMatch && timeMatch) {
                        sheet.getRange(i + 2, 4).setValue(sanitizeSpreadsheetText(newIt.desc));
                        sheet.getRange(i + 2, 5).setValue(sanitizeSpreadsheetText(newIt.weight || ""));
                        sheet.getRange(i + 2, 6).setValue(Number(newIt.amount));
                        rapikanJedaHarianLog(sheet);
                        notifyAppOnSheetChange();
                        return jsonResponse({ status: "UPDATED" });
                    }
                }
            }
            return jsonResponse({ status: "NOT_FOUND" });
        }

        return jsonResponse({ status: "UNKNOWN_ACTION" });
    } catch (err) {
        return jsonResponse({ status: "ERROR", message: err.toString() });
    } finally {
        lock.releaseLock();
    }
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
            .addItem("Perbarui Format & Warna Tabel (Kuningkan Item >= 1)", "buatHeaderTabel")
            .addToUi();
    } catch (e) { }
}