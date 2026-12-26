"use strict";
var __assign = (this && this.__assign) || function () {
    __assign = Object.assign || function(t) {
        for (var s, i = 1, n = arguments.length; i < n; i++) {
            s = arguments[i];
            for (var p in s) if (Object.prototype.hasOwnProperty.call(s, p))
                t[p] = s[p];
        }
        return t;
    };
    return __assign.apply(this, arguments);
};
var __awaiter = (this && this.__awaiter) || function (thisArg, _arguments, P, generator) {
    function adopt(value) { return value instanceof P ? value : new P(function (resolve) { resolve(value); }); }
    return new (P || (P = Promise))(function (resolve, reject) {
        function fulfilled(value) { try { step(generator.next(value)); } catch (e) { reject(e); } }
        function rejected(value) { try { step(generator["throw"](value)); } catch (e) { reject(e); } }
        function step(result) { result.done ? resolve(result.value) : adopt(result.value).then(fulfilled, rejected); }
        step((generator = generator.apply(thisArg, _arguments || [])).next());
    });
};
var __generator = (this && this.__generator) || function (thisArg, body) {
    var _ = { label: 0, sent: function() { if (t[0] & 1) throw t[1]; return t[1]; }, trys: [], ops: [] }, f, y, t, g;
    return g = { next: verb(0), "throw": verb(1), "return": verb(2) }, typeof Symbol === "function" && (g[Symbol.iterator] = function() { return this; }), g;
    function verb(n) { return function (v) { return step([n, v]); }; }
    function step(op) {
        if (f) throw new TypeError("Generator is already executing.");
        while (_) try {
            if (f = 1, y && (t = op[0] & 2 ? y["return"] : op[0] ? y["throw"] || ((t = y["return"]) && t.call(y), 0) : y.next) && !(t = t.call(y, op[1])).done) return t;
            if (y = 0, t) op = [op[0] & 2, t.value];
            switch (op[0]) {
                case 0: case 1: t = op; break;
                case 4: _.label++; return { value: op[1], done: false };
                case 5: _.label++; y = op[1]; op = [0]; continue;
                case 7: op = _.ops.pop(); _.trys.pop(); continue;
                default:
                    if (!(t = _.trys, t = t.length > 0 && t[t.length - 1]) && (op[0] === 6 || op[0] === 2)) { _ = 0; continue; }
                    if (op[0] === 3 && (!t || (op[1] > t[0] && op[1] < t[3]))) { _.label = op[1]; break; }
                    if (op[0] === 6 && _.label < t[1]) { _.label = t[1]; t = op; break; }
                    if (t && _.label < t[2]) { _.label = t[2]; _.ops.push(op); break; }
                    if (t[2]) _.ops.pop();
                    _.trys.pop(); continue;
            }
            op = body.call(thisArg, _);
        } catch (e) { op = [6, e]; y = 0; } finally { f = t = 0; }
        if (op[0] & 5) throw op[1]; return { value: op[0] ? op[1] : void 0, done: true };
    }
};
var __asyncValues = (this && this.__asyncValues) || function (o) {
    if (!Symbol.asyncIterator) throw new TypeError("Symbol.asyncIterator is not defined.");
    var m = o[Symbol.asyncIterator], i;
    return m ? m.call(o) : (o = typeof __values === "function" ? __values(o) : o[Symbol.iterator](), i = {}, verb("next"), verb("throw"), verb("return"), i[Symbol.asyncIterator] = function () { return this; }, i);
    function verb(n) { i[n] = o[n] && function (v) { return new Promise(function (resolve, reject) { v = o[n](v), settle(resolve, reject, v.done, v.value); }); }; }
    function settle(resolve, reject, d, v) { Promise.resolve(v).then(function(v) { resolve({ value: v, done: d }); }, reject); }
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.strangers = exports.charts = exports.read = exports.same = exports.streams = exports.sheet = exports.images = exports.load = void 0;
// What people write with the types. Nothing runs it: types.spec.js only compiles it, and it must
// have no error. It needs the types of Node
var fs = require("fs");
var index_1 = require("../../index");
var workbook = new index_1.Workbook();
var worksheet = workbook.addWorksheet('one');
// what the functions that take a file accept
function load(node, bytes, array) {
    return __awaiter(this, void 0, void 0, function () {
        var written, own, plain, copy;
        return __generator(this, function (_a) {
            switch (_a.label) {
                case 0: return [4 /*yield*/, workbook.xlsx.load(node)];
                case 1:
                    _a.sent();
                    return [4 /*yield*/, workbook.xlsx.load(bytes)];
                case 2:
                    _a.sent();
                    return [4 /*yield*/, workbook.xlsx.load(array)];
                case 3:
                    _a.sent();
                    return [4 /*yield*/, workbook.xlsx.load(fs.readFileSync('a.xlsx'))];
                case 4:
                    _a.sent();
                    return [4 /*yield*/, workbook.xlsx.writeBuffer()];
                case 5:
                    written = _a.sent();
                    return [4 /*yield*/, workbook.xlsx.load(written)];
                case 6:
                    _a.sent();
                    own = written;
                    plain = written;
                    copy = Buffer.from(written);
                    return [2 /*return*/, [own, plain, copy, written.byteLength]];
            }
        });
    });
}
exports.load = load;
function images(node, bytes, array) {
    var id = workbook.addImage({ buffer: node, extension: 'png' });
    workbook.addImage({ buffer: bytes, extension: 'jpeg' });
    workbook.addImage({ buffer: array, extension: 'gif' });
    workbook.addImage({ base64: 'AAAA', extension: 'png' });
    workbook.addImage({ filename: 'a.png', extension: 'png' });
    workbook.addImage(workbook.getImage(id));
    worksheet.addImage(id, 'A1:B2');
    worksheet.addImage(id, { tl: { col: 0, row: 31 }, br: { col: 15, row: 31 } });
    worksheet.addImage(id, { tl: { col: 0.5, row: 1.5 }, br: { col: 2, row: 3 }, editAs: 'oneCell' });
    worksheet.addImage(id, { tl: { nativeCol: 1, nativeRow: 2 }, br: { nativeCol: 3, nativeRow: 4, nativeRowOff: 9525 } });
    worksheet.addImage(id, { tl: { col: 1, row: 1 }, ext: { width: 10, height: 20 }, hyperlinks: { hyperlink: 'https://example.com' } });
    worksheet.getImages().forEach(function (image) {
        worksheet.addImage(Number(image.imageId), image.range);
        var _a = image.range.tl, nativeCol = _a.nativeCol, nativeRow = _a.nativeRow;
        return nativeCol + nativeRow;
    });
}
exports.images = images;
function sheet(range) {
    worksheet.pageSetup.paperSize = 8 /* A3 */;
    worksheet.pageSetup.paperSize = 9 /* A4 */;
    worksheet.dataValidations.add('D2:D9999', { type: 'list', formulae: ['"a,b"'] });
    var rule = worksheet.dataValidations.find('D2');
    var type = rule && rule.type;
    worksheet.dataValidations.remove('D2:D9999');
    range.forEachAddress(function (address, row, col) {
        worksheet.getCell(address).value = row + col;
    });
    var dimensions = worksheet.addRow([1, 2, 3]).dimensions;
    var columns = dimensions ? dimensions.max - dimensions.min : 0;
    worksheet.addTable({
        name: 'Table',
        ref: 'A1',
        style: { theme: null, showRowStripes: true },
        columns: [{ name: 'one' }],
        rows: [[1]],
    });
    var color = { argb: 'FFFF0000' };
    worksheet.addConditionalFormatting({
        ref: 'A1:A9',
        rules: [
            {
                type: 'dataBar',
                priority: 1,
                cfvo: [{ type: 'min' }, { type: 'max' }],
                color: color,
                borderColor: color,
                negativeFillColor: color,
                negativeBorderColor: color,
                axisColor: color,
            },
        ],
    });
    var cell = worksheet.getCell('A1');
    cell.note = { texts: [{ text: 'note' }], author: 'me', size: { width: 200, height: 100 } };
    return [type, columns, parseInt(cell.col, 10), Number(cell.row)];
}
exports.sheet = sheet;
function streams() {
    var e_1, _a, e_2, _b;
    return __awaiter(this, void 0, void 0, function () {
        var writer, _c, _d, reader, name_1, column, reader_1, reader_1_1, row, typed, e_2_1, e_1_1;
        return __generator(this, function (_e) {
            switch (_e.label) {
                case 0:
                    writer = new index_1.stream.xlsx.WorkbookWriter({ stream: fs.createWriteStream('a.xlsx') });
                    writer.stream.on('error', function () { return undefined; });
                    writer.addWorksheet('one').addRow([1]).commit();
                    return [4 /*yield*/, writer.commit()];
                case 1:
                    _e.sent();
                    return [4 /*yield*/, workbook.xlsx.write(fs.createWriteStream('b.xlsx'))];
                case 2:
                    _e.sent();
                    return [4 /*yield*/, workbook.xlsx.read(fs.createReadStream('b.xlsx'))];
                case 3:
                    _e.sent();
                    workbook.csv.createInputStream().on('done', function () { return undefined; });
                    _e.label = 4;
                case 4:
                    _e.trys.push([4, 20, 21, 26]);
                    _c = __asyncValues(new index_1.stream.xlsx.WorkbookReader('a.xlsx', {}));
                    _e.label = 5;
                case 5: return [4 /*yield*/, _c.next()];
                case 6:
                    if (!(_d = _e.sent(), !_d.done)) return [3 /*break*/, 19];
                    reader = _d.value;
                    name_1 = reader.name;
                    column = reader.getColumn(1);
                    _e.label = 7;
                case 7:
                    _e.trys.push([7, 12, 13, 18]);
                    reader_1 = (e_2 = void 0, __asyncValues(reader));
                    _e.label = 8;
                case 8: return [4 /*yield*/, reader_1.next()];
                case 9:
                    if (!(reader_1_1 = _e.sent(), !reader_1_1.done)) return [3 /*break*/, 11];
                    row = reader_1_1.value;
                    typed = row;
                    typed.getCell(name_1).value = column.number;
                    _e.label = 10;
                case 10: return [3 /*break*/, 8];
                case 11: return [3 /*break*/, 18];
                case 12:
                    e_2_1 = _e.sent();
                    e_2 = { error: e_2_1 };
                    return [3 /*break*/, 18];
                case 13:
                    _e.trys.push([13, , 16, 17]);
                    if (!(reader_1_1 && !reader_1_1.done && (_b = reader_1.return))) return [3 /*break*/, 15];
                    return [4 /*yield*/, _b.call(reader_1)];
                case 14:
                    _e.sent();
                    _e.label = 15;
                case 15: return [3 /*break*/, 17];
                case 16:
                    if (e_2) throw e_2.error;
                    return [7 /*endfinally*/];
                case 17: return [7 /*endfinally*/];
                case 18: return [3 /*break*/, 5];
                case 19: return [3 /*break*/, 26];
                case 20:
                    e_1_1 = _e.sent();
                    e_1 = { error: e_1_1 };
                    return [3 /*break*/, 26];
                case 21:
                    _e.trys.push([21, , 24, 25]);
                    if (!(_d && !_d.done && (_a = _c.return))) return [3 /*break*/, 23];
                    return [4 /*yield*/, _a.call(_c)];
                case 22:
                    _e.sent();
                    _e.label = 23;
                case 23: return [3 /*break*/, 25];
                case 24:
                    if (e_1) throw e_1.error;
                    return [7 /*endfinally*/];
                case 25: return [7 /*endfinally*/];
                case 26: return [2 /*return*/];
            }
        });
    });
}
exports.streams = streams;
exports.same = workbook;
// what people read must not get wider
function read(position, image, style, table) {
    var col = position.tl.col;
    var buffer = image.buffer;
    var theme = style.theme;
    worksheet.addImage(1, position);
    var added = worksheet.addTable(table).style.theme;
    var stored = workbook.getImage(1).buffer;
    return [col, buffer, theme, added, stored];
}
exports.read = read;
function charts() {
    worksheet.addChart({ type: 'column', data: 'A1:C13' }, 'F2:M18');
    worksheet.addChart({
        type: 'column',
        title: { richText: [{ text: 'Sales', font: { bold: true, color: '#C00000' } }] },
        legend: { position: 'topRight', font: { size: 9 } },
        series: [
            { name: { formula: 'B1' }, categories: 'A2:A13', values: 'B2:B13', color: { theme: 4, tint: 0.4 } },
            {
                name: 'Margin',
                values: 'D2:D13',
                type: 'line',
                axis: 'secondary',
                line: { width: 3, dash: 'longDash' },
                marker: { symbol: 'diamond', size: 8 },
                labels: { position: 'above', numFmt: '0%' },
                points: [{ index: 0, color: '#00B050' }],
            },
        ],
        xAxis: { min: new Date(0), majorUnit: 1, majorTimeUnit: 'months', title: { formula: 'A1' } },
        yAxis: { gridlines: false, minorGridlines: { color: '#112233' }, crosses: 'max' },
        y2Axis: { title: false, logBase: 10 },
    }, { tl: { col: 5, row: 19 }, br: { col: 13, row: 36 }, editAs: 'twoCell' });
    var options = { type: 'pie', data: 'Sales', labels: { percent: true }, legend: 'right' };
    // the font and the color of a cell are good for a chart
    options.font = worksheet.getCell('A1').font;
    var chart = worksheet.addChart(options, { tl: { col: 1, row: 1 }, ext: { width: 480, height: 288 } });
    chart.options = __assign(__assign({}, chart.options), { title: 'New' });
    var row = chart.range.tl.row;
    new index_1.stream.xlsx.WorkbookWriter({}).addWorksheet('one').addChart(options, { tl: { col: 1, row: row } });
    worksheet.removeChart(chart);
    worksheet.addChart({
        type: 'bubble',
        bubbleScale: 40,
        series: [
            {
                categories: 'A2:A9',
                values: 'B2:B9',
                sizes: 'C2:C9',
                labels: { size: true },
                trendline: { type: 'polynomial', order: 3, line: { dash: 'dash' } },
                errorBars: { type: 'custom', plus: 'D2:D9', direction: 'plus' },
                xErrorBars: { type: 'fixed', value: 1, endCap: false },
            },
        ],
    }, 'E2');
    var panel = workbook.addChartsheet('Panel', { type: 'radar', radarStyle: 'filled', data: 'Data!A1:C9' }, { state: 'hidden' });
    panel.chart.options = __assign(__assign({}, panel.chart.options), { title: 'New' });
    workbook.chartsheets.forEach(function (sheet) { return workbook.removeChartsheet(sheet); });
    worksheet.getCharts().forEach(function (own) {
        if (own.isFromFile === true) {
            var cells = own.series[0].values;
            return [own.type === 'waterfall', own.type === 'column', own.title, own.range && own.range.tl.col, cells];
        }
        worksheet.removeChart(own);
        return own.options.series;
    });
    return worksheet.getCharts();
}
exports.charts = charts;
function strangers(file) {
    var e_3, _a, e_4, _b;
    return __awaiter(this, void 0, void 0, function () {
        var _c, sheets, hasMacros, found, _d, _e, _f, sheet_1, rows, _i, rows_1, _g, number, values, e_3_1, _h, _j, rows, e_4_1, error_1;
        return __generator(this, function (_k) {
            switch (_k.label) {
                case 0: return [4 /*yield*/, index_1.listSheets(file, { timeoutMs: 5000 })];
                case 1:
                    _c = _k.sent(), sheets = _c.sheets, hasMacros = _c.hasMacros;
                    if (hasMacros || sheets[0].state !== 'visible')
                        return [2 /*return*/, []];
                    found = [];
                    _k.label = 2;
                case 2:
                    _k.trys.push([2, 26, , 27]);
                    _k.label = 3;
                case 3:
                    _k.trys.push([3, 8, 9, 14]);
                    _d = __asyncValues(index_1.readRows(file, { values: 'plain', sheets: [sheets[0].name, 2], maxRows: 100 }));
                    _k.label = 4;
                case 4: return [4 /*yield*/, _d.next()];
                case 5:
                    if (!(_e = _k.sent(), !_e.done)) return [3 /*break*/, 7];
                    _f = _e.value, sheet_1 = _f.sheet, rows = _f.rows;
                    for (_i = 0, rows_1 = rows; _i < rows_1.length; _i++) {
                        _g = rows_1[_i], number = _g.number, values = _g.values;
                        found.push(sheet_1.name, number, values[1]);
                    }
                    _k.label = 6;
                case 6: return [3 /*break*/, 4];
                case 7: return [3 /*break*/, 14];
                case 8:
                    e_3_1 = _k.sent();
                    e_3 = { error: e_3_1 };
                    return [3 /*break*/, 14];
                case 9:
                    _k.trys.push([9, , 12, 13]);
                    if (!(_e && !_e.done && (_a = _d.return))) return [3 /*break*/, 11];
                    return [4 /*yield*/, _a.call(_d)];
                case 10:
                    _k.sent();
                    _k.label = 11;
                case 11: return [3 /*break*/, 13];
                case 12:
                    if (e_3) throw e_3.error;
                    return [7 /*endfinally*/];
                case 13: return [7 /*endfinally*/];
                case 14:
                    _k.trys.push([14, 19, 20, 25]);
                    _h = __asyncValues(index_1.readRows('a.csv', { format: 'csv' }));
                    _k.label = 15;
                case 15: return [4 /*yield*/, _h.next()];
                case 16:
                    if (!(_j = _k.sent(), !_j.done)) return [3 /*break*/, 18];
                    rows = _j.value.rows;
                    rows[0].values[1] = { formula: 'A1' };
                    _k.label = 17;
                case 17: return [3 /*break*/, 15];
                case 18: return [3 /*break*/, 25];
                case 19:
                    e_4_1 = _k.sent();
                    e_4 = { error: e_4_1 };
                    return [3 /*break*/, 25];
                case 20:
                    _k.trys.push([20, , 23, 24]);
                    if (!(_j && !_j.done && (_b = _h.return))) return [3 /*break*/, 22];
                    return [4 /*yield*/, _b.call(_h)];
                case 21:
                    _k.sent();
                    _k.label = 22;
                case 22: return [3 /*break*/, 24];
                case 23:
                    if (e_4) throw e_4.error;
                    return [7 /*endfinally*/];
                case 24: return [7 /*endfinally*/];
                case 25: return [3 /*break*/, 27];
                case 26:
                    error_1 = _k.sent();
                    if (!(error_1 instanceof index_1.IsolatedReadError) || error_1.code !== 'OXCEL_LIMIT')
                        throw error_1;
                    return [3 /*break*/, 27];
                case 27: return [2 /*return*/, found];
            }
        });
    });
}
exports.strangers = strangers;
//# sourceMappingURL=usage.js.map