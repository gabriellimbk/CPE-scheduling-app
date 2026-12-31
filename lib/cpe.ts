import path from "node:path";
import zlib from "node:zlib";
import JSZip from "jszip";
import XlsxPopulate from "xlsx-populate";

type Duty = "I" | "AA" | "S";

type TimetableRow = {
  date: Date;
  time: string;
  code: string;
  paper: string;
  subjectName: string;
  moa: string;
  duration: string;
  remarks: string;
};

type ExamRow = {
  date: string;
  session: string;
  paper: string;
  subjectName: string;
  normal: number;
  aa: number;
};

type Group = {
  date: string;
  session: string;
  papers: string[];
  subjects: string[];
};

type Paper = {
  column: number;
  unavailabilityColumn: number;
  date: string;
  code: string;
  subject: string;
  session: string;
  required: Record<Duty, number>;
  normalMinutes: number;
  aaMinutes: number;
};

type Invigilator = {
  row: number;
  name: string;
  subjectTokens: Set<string>;
  unavailableColumns: Set<number>;
  assignments: Map<number, Duty>;
  counts: Record<Duty, number>;
  minutes: number;
  amCount: number;
  pmCount: number;
  dateSessions: Map<string, Set<string>>;
};

const TEMPLATE_DIR = path.join(process.cwd(), "templates");
const EXAM_TEMPLATE = path.join(TEMPLATE_DIR, "Exam Dates Template.xlsx");
const MAIN_EXAM_START = new Date(2025, 9, 27);
const EXCLUDED_PAPERS = new Set(["9539/03"]);
const YELLOW = "FFFFFF00";
const BLACK = "FF000000";
const ORANGE = "FFFFC0C0";
const HEADER_GREY = "FFD9D9D9";
const RED = "FFFF0000";
const CENTER = "center";

function pad(number: number) {
  return String(number).padStart(2, "0");
}

function formatDate(date: Date) {
  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()}`;
}

function parseDate(value: string) {
  const match = value.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;
  return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]));
}

function cellText(value: unknown) {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return formatDate(value);
  if (typeof value === "number") return Number.isInteger(value) ? String(value) : String(value);
  return String(value).replace(/\s+/g, " ").trim();
}

function clean(value: unknown) {
  return cellText(value).replace(/\s+/g, " ").trim();
}

function asInt(value: unknown) {
  if (value === null || value === undefined || value === "") return 0;
  if (typeof value === "number") return Math.round(value);
  const parsed = Number(String(value).trim());
  return Number.isFinite(parsed) ? Math.round(parsed) : 0;
}

function convertToMinutes(value: unknown) {
  if (value === null || value === undefined || value === "") return 0;
  if (typeof value === "number") return Math.round(value < 1 ? value * 1440 : value);
  const text = String(value).trim();
  const match = text.match(/^(\d{1,2}):(\d{2})$/);
  if (match) return Number(match[1]) * 60 + Number(match[2]);
  const parsed = Number(text);
  return Number.isFinite(parsed) ? Math.round(parsed) : 0;
}

function sessionFromTime(value: unknown, row?: number): "AM" | "PM" {
  const text = clean(value).toUpperCase().replace(/([AP])\.\s*M\.?/g, "$1M");
  const invalid = () => new Error(
    "Invalid exam start time" + (row ? " in row " + row : "") +
    ". Use an Excel time, 13:30 or 1:30 PM. For time ranges, specify AM or PM on the start time or use a 24-hour clock."
  );
  // Excel stores a time as the fractional part of a day.
  if (/^(?:0?\.\d+|0)$/.test(text)) return Number(text) >= 0.5 ? "PM" : "AM";
  if (typeof value === "number" && value >= 30000 && value < 3000000) {
    return value % 1 >= 0.5 ? "PM" : "AM";
  }
  const [start, end] = text.split(/\s*(?:[-–—]|\bTO\b)\s*/);
  const parts = start.match(/^(\d{1,2})(?:[:.]?(\d{2})(?::(\d{2}))?)?\s*(AM|PM)?$/);
  if (!parts || Number(parts[2] ?? 0) > 59 || Number(parts[3] ?? 0) > 59) throw invalid();
  const hour = Number(parts[1]);
  if (parts[4]) {
    if (hour < 1 || hour > 12) throw invalid();
    return parts[4] === "PM" ? "PM" : "AM";
  }
  if (hour > 23 || !parts[2]) throw invalid();
  // "1:30 - 4:30 PM" is unambiguous, unlike "11:30 - 1:00 PM".
  if (end && /PM$/.test(end) && hour > 0 && hour < 12) {
    const finish = end.match(/^(\d{1,2})(?:[:.]?(\d{2}))?\s*PM$/);
    if (!finish || Number(finish[1]) > 12 || hour > Number(finish[1]) % 12) throw invalid();
    return "PM";
  }
  return hour >= 12 ? "PM" : "AM";
}

function durationToMinutes(duration: string) {
  const match = duration.trim().match(/^(\d+):(\d{2})$/);
  if (!match) return 0;
  return Number(match[1]) * 60 + Number(match[2]);
}

function defaultAaMinutes(normalMinutes: number) {
  if (normalMinutes <= 0) return normalMinutes;
  return Math.ceil((normalMinutes * 1.25) / 5) * 5;
}

function timeRangeEnd(timeText: string) {
  return timeText.match(/-\s*(\d{1,2}:\d{2})\s*$/)?.[1] ?? "";
}

function addMinutesToClock(clockText: string, minutes: number) {
  const match = clockText.match(/^(\d{1,2}):(\d{2})$/);
  if (!match) return clockText;
  const date = new Date(2000, 0, 1, Number(match[1]), Number(match[2]) + minutes);
  return `${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

function columnName(columnNumber: number) {
  let name = "";
  let column = columnNumber;
  while (column > 0) {
    column -= 1;
    name = String.fromCharCode(65 + (column % 26)) + name;
    column = Math.floor(column / 26);
  }
  return name;
}

function decodePdfString(value: string) {
  let text = value;
  if (text.startsWith("(") && text.endsWith(")")) text = text.slice(1, -1);
  let output = "";
  for (let index = 0; index < text.length; index++) {
    const char = text[index];
    if (char === "\\" && index + 1 < text.length) {
      const next = text[++index];
      if (next === "n") output += "\n";
      else if (next === "r") output += "\r";
      else if (next === "t") output += "\t";
      else if (next === "b") output += "\b";
      else if (next === "f") output += "\f";
      else output += next;
    } else {
      output += char;
    }
  }
  return output;
}

function inflateMaybe(bytes: Buffer) {
  const candidates = [bytes, bytes.length > 6 ? bytes.subarray(2, bytes.length - 4) : null].filter(Boolean) as Buffer[];
  for (const candidate of candidates) {
    try {
      return zlib.inflateSync(candidate);
    } catch {
      try {
        return zlib.inflateRawSync(candidate);
      } catch {
        // Try the next stream wrapper.
      }
    }
  }
  return null;
}

function pdfTextItems(pdfBuffer: Buffer) {
  const latin = pdfBuffer.toString("latin1");
  const items: Array<{ stream: number; x: number; y: number; text: string }> = [];
  let position = 0;
  let streamNumber = 0;

  while (position >= 0) {
    const streamIndex = latin.indexOf("stream", position);
    if (streamIndex < 0) break;
    let dataStart = streamIndex + "stream".length;
    if (pdfBuffer[dataStart] === 13 && pdfBuffer[dataStart + 1] === 10) dataStart += 2;
    else if (pdfBuffer[dataStart] === 10 || pdfBuffer[dataStart] === 13) dataStart += 1;
    const endIndex = latin.indexOf("endstream", dataStart);
    if (endIndex < 0) break;
    let dataEnd = endIndex;
    while (dataEnd > dataStart && (pdfBuffer[dataEnd - 1] === 10 || pdfBuffer[dataEnd - 1] === 13)) dataEnd--;
    const dictStart = latin.lastIndexOf("<<", streamIndex);
    const dictText = dictStart >= 0 ? latin.slice(dictStart, streamIndex) : "";
    let streamBytes = pdfBuffer.subarray(dataStart, dataEnd);
    if (dictText.includes("/FlateDecode")) {
      const inflated = inflateMaybe(streamBytes);
      if (!inflated) {
        position = endIndex + "endstream".length;
        continue;
      }
      streamBytes = inflated;
    }
    const text = streamBytes.toString("latin1");
    if (/\bBT\b/.test(text) && (/\bTJ\b/.test(text) || /\bTj\b/.test(text))) {
      streamNumber++;
      const pattern = /(?:-?\d+(?:\.\d+)?\s+){4}(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s+Tm([\s\S]*?)(?:ET)/g;
      for (const match of text.matchAll(pattern)) {
        const parts = [...match[3].matchAll(/\((?:\\.|[^\\)])*\)/g)].map((part) => decodePdfString(part[0]));
        const value = parts.join("").replace(/\s+/g, " ").trim();
        if (value) items.push({ stream: streamNumber, x: Number(match[1]), y: Number(match[2]), text: value });
      }
    }
    position = endIndex + "endstream".length;
  }
  return items;
}

function firstCell(cells: Array<{ x: number; text: string }>, minX: number, maxX: number) {
  return cells.find((cell) => cell.x >= minX && cell.x < maxX)?.text ?? "";
}

function joinCell(cells: Array<{ x: number; text: string }>, minX: number, maxX: number) {
  return cells
    .filter((cell) => cell.x >= minX && cell.x < maxX)
    .sort((a, b) => a.x - b.x)
    .map((cell) => cell.text)
    .join(" ")
    .replace(/\s+/g, " ")
    .trim();
}

function timetableRowsFromPdf(pdfBuffer: Buffer) {
  const groups = new Map<string, Array<{ x: number; text: string }>>();
  for (const item of pdfTextItems(pdfBuffer)) {
    if (item.x < 45 || item.x > 540 || item.y <= 50) continue;
    const key = `${item.stream}|${Math.round(item.y * 10) / 10}`;
    const cells = groups.get(key) ?? [];
    cells.push({ x: item.x, text: item.text });
    groups.set(key, cells);
  }

  const rows: TimetableRow[] = [];
  for (const cells of groups.values()) {
    cells.sort((a, b) => a.x - b.x);
    const dateText = firstCell(cells, 45, 80);
    const code = firstCell(cells, 125, 153);
    const date = parseDate(dateText);
    if (!date || !/^\d{4}$/.test(code)) continue;
    rows.push({
      date,
      time: firstCell(cells, 80, 125),
      code,
      paper: firstCell(cells, 153, 180),
      subjectName: joinCell(cells, 180, 290),
      moa: firstCell(cells, 290, 380),
      duration: firstCell(cells, 380, 420),
      remarks: joinCell(cells, 420, 540)
    });
  }
  return rows;
}

function applyBorder(range: any) {
  range.style("border", true);
}

function setFill(cellOrRange: any, color?: string) {
  if (!color) cellOrRange.style("fill", undefined);
  else cellOrRange.style("fill", { type: "solid", color: { rgb: color } });
}

function setText(sheet: any, row: number, column: number, value: unknown) {
  sheet.cell(row, column).value(value === undefined ? "" : value);
}

async function normalizeXlsxPackage(buffer: Buffer) {
  const zip = await JSZip.loadAsync(buffer);

  const workbookFile = zip.file("xl/workbook.xml");
  if (workbookFile) {
    let workbookXml = await workbookFile.async("string");
    const rootMatch = workbookXml.match(/<workbook\b[^>]*>/);
    if (rootMatch && workbookXml.includes("r:id") && !rootMatch[0].includes("xmlns:r=")) {
      workbookXml = workbookXml.replace(
        /<workbook\b/,
        '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
      );
      zip.file("xl/workbook.xml", workbookXml);
    }
  }

  const contentTypesFile = zip.file("[Content_Types].xml");
  if (contentTypesFile) {
    let contentTypesXml = await contentTypesFile.async("string");
    const worksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    const worksheetFiles = Object.keys(zip.files).filter((name) => /^xl\/worksheets\/sheet\d+\.xml$/.test(name));
    for (const worksheet of worksheetFiles) {
      const partName = `/${worksheet}`;
      if (!contentTypesXml.includes(`PartName="${partName}"`)) {
        contentTypesXml = contentTypesXml.replace(
          "</Types>",
          `<Override PartName="${partName}" ContentType="${worksheetContentType}"/></Types>`
        );
      }
    }
    zip.file("[Content_Types].xml", contentTypesXml);
  }

  const stylesFile = zip.file("xl/styles.xml");
  if (stylesFile) {
    const stylesXml = (await stylesFile.async("string")).replaceAll("<fill/>", "<fill><patternFill/></fill>");
    zip.file("xl/styles.xml", stylesXml);
  }

  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

async function outputWorkbook(workbook: any) {
  const output = await workbook.outputAsync() as Buffer;
  return normalizeXlsxPackage(output);
}

function usedLastRow(sheet: any) {
  const range = sheet.usedRange();
  return range ? range.endCell().rowNumber() : 1;
}

function usedLastColumn(sheet: any) {
  const range = sheet.usedRange();
  return range ? range.endCell().columnNumber() : 1;
}

function normalizedHeader(value: unknown) {
  return clean(value).toLowerCase().replace(/[^a-z0-9]+/g, "");
}

function findHeaderColumnOptional(sheet: any, row: number, headers: string[]) {
  const targets = new Set(headers.map(normalizedHeader));
  for (let column = 1; column <= usedLastColumn(sheet); column++) {
    if (targets.has(normalizedHeader(sheet.cell(row, column).value()))) return column;
  }
  return 0;
}

function findHeaderColumnInRow(sheet: any, row: number, headers: string[]) {
  const column = findHeaderColumnOptional(sheet, row, headers);
  if (!column) throw new Error(`Could not find '${headers[0]}' in row ${row} of sheet '${sheet.name()}'.`);
  return column;
}

function timetableColumns(sheet: any) {
  // The iEXAMS export normally has two title rows. Leave those rows as
  // supplied, including when the school has removed either or both of them.
  const header = [3, 2, 1].find(row => findHeaderColumnOptional(sheet, row, ["Date"]) &&
    findHeaderColumnOptional(sheet, row, ["Subject Code"]));
  if (!header) throw new Error("Could not find the Date and Subject Code headings in the first three rows.");
  const ecEnd = findHeaderColumnOptional(sheet, header, ["EC End Time"]);
  return {
    header,
    detail: header + 1,
    firstPaper: header + 2,
    date: findHeaderColumnInRow(sheet, header, ["Date"]),
    time: findHeaderColumnInRow(sheet, header, ["Time"]),
    code: findHeaderColumnInRow(sheet, header, ["Subject Code"]),
    paperNo: findHeaderColumnInRow(sheet, header, ["Paper No"]),
    subjectName: findHeaderColumnInRow(sheet, header, ["Subject Name"]),
    duration: findHeaderColumnInRow(sheet, header, ["Duration (HH:MM)", "Duration"]),
    remarks: findHeaderColumnOptional(sheet, header, ["Remarks"]),
    total: findHeaderColumnOptional(sheet, header + 1, ["Total"]),
    ecEnd
  };
}

function helperColumns(sheet: any, header: number) {
  const invigilators = findHeaderColumnOptional(sheet, header, ["No. of Invigilators"]);
  const duration = findHeaderColumnOptional(sheet, header, ["Duration of Papers"]);
  return { invigilators, duration };
}

async function readSubjectCodes(buffer: Buffer) {
  const workbook = await XlsxPopulate.fromDataAsync(buffer);
  const sheet = workbook.sheet(0);
  const codes = new Set<string>();
  for (let row = 2; row <= usedLastRow(sheet); row++) {
    const value = clean(sheet.cell(row, 1).value());
    if (/^\d{4}$/.test(value)) codes.add(value);
  }
  if (codes.size === 0) throw new Error("No four-digit subject codes found in the selected workbook.");
  return codes;
}

export async function createExamDateSheet(subjectCodesBuffer: Buffer, timetablePdfBuffer: Buffer) {
  const subjectCodes = await readSubjectCodes(subjectCodesBuffer);
  const allRows = timetableRowsFromPdf(timetablePdfBuffer);
  if (allRows.length === 0) throw new Error("No timetable rows could be extracted from the PDF. The PDF may be scanned or use an unsupported encoding.");

  const rows = allRows
    .filter((row) => row.date >= MAIN_EXAM_START && subjectCodes.has(row.code) && row.moa === "WRITTEN" && !EXCLUDED_PAPERS.has(`${row.code}/${row.paper}`.toUpperCase()))
    .sort((a, b) => a.date.getTime() - b.date.getTime() || a.time.localeCompare(b.time) || a.code.localeCompare(b.code) || a.paper.localeCompare(b.paper));
  if (rows.length === 0) throw new Error("No matching written exam rows found. Check that the subject codes workbook and timetable PDF are for the same exam year.");

  const workbook = await XlsxPopulate.fromFileAsync(EXAM_TEMPLATE);
  const sheet = workbook.sheet("Exam Dates");
  const lastRow = Math.max(3, rows.length + 3);
  for (let row = 4; row <= Math.max(usedLastRow(sheet), lastRow); row++) {
    for (let column = 1; column <= 23; column++) {
      sheet.cell(row, column).value(null);
      sheet.cell(row, column).formula(null);
    }
    if (row <= lastRow) applyBorder(sheet.range(`A${row}:W${row}`));
  }

  rows.forEach((row, index) => {
    const outRow = index + 4;
    const dateText = formatDate(row.date);
    const paperText = `${row.code}/${row.paper}`;
    const normalMinutes = durationToMinutes(row.duration);
    const aaMinutes = defaultAaMinutes(normalMinutes);
    const endTime = timeRangeEnd(row.time);
    const ecEnd = addMinutesToClock(endTime, aaMinutes - normalMinutes);
    setText(sheet, outRow, 1, dateText);
    setText(sheet, outRow, 2, row.time);
    setText(sheet, outRow, 3, row.code);
    setText(sheet, outRow, 4, row.paper);
    setText(sheet, outRow, 5, row.subjectName);
    setText(sheet, outRow, 7, row.moa);
    setText(sheet, outRow, 8, row.duration);
    setText(sheet, outRow, 9, row.remarks);
    sheet.cell(outRow, 14).formula(`SUM(J${outRow}:M${outRow})`);
    setText(sheet, outRow, 15, ecEnd);
    setText(sheet, outRow, 19, dateText);
    setText(sheet, outRow, 20, paperText);
    setText(sheet, outRow, 21, sessionFromTime(row.time));
    setText(sheet, outRow, 22, normalMinutes);
    setText(sheet, outRow, 23, aaMinutes);
  });

  return outputWorkbook(workbook);
}

function joinDeduped(values: string[]) {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const value of values) {
    const text = value.trim();
    const key = text.replace(/\s+/g, " ").toUpperCase();
    if (!text || seen.has(key)) continue;
    seen.add(key);
    result.push(text);
  }
  return result.join(", ");
}

function collectExamRows(examSheet: any) {
  const rows: ExamRow[] = [];
  const columns = timetableColumns(examSheet);
  const helpers = helperColumns(examSheet, columns.header);
  for (let row = columns.firstPaper; row <= usedLastRow(examSheet); row++) {
    const sourceDate = clean(examSheet.cell(row, columns.date).value());
    const timeText = clean(examSheet.cell(row, columns.time).value());
    const code = clean(examSheet.cell(row, columns.code).value());
    const paperNo = clean(examSheet.cell(row, columns.paperNo).value());
    const subjectName = clean(examSheet.cell(row, columns.subjectName).value());
    const remarks = columns.remarks ? clean(examSheet.cell(row, columns.remarks).value()) : "";
    if (!sourceDate && !code && !paperNo && !subjectName) continue;
    const paper = `${code}/${paperNo}`;
    const session = (helpers.duration ? clean(examSheet.cell(row, helpers.duration).value()) : "").toUpperCase() || sessionFromTime(timeText, row);
    const normal = convertToMinutes(helpers.duration ? examSheet.cell(row, helpers.duration + 1).value() : undefined) || convertToMinutes(examSheet.cell(row, columns.duration).value());
    let aa = convertToMinutes(helpers.duration ? examSheet.cell(row, helpers.duration + 2).value() : undefined) || normal;
    if (/admin\s+break/i.test(remarks) && normal) aa = Math.round((normal * 1.25) / 5) * 5;
    // An undated paper stays visible in Step 1 but is never scheduled.
    rows.push({ date: sourceDate || UNDATED, session, paper, subjectName, normal, aa });
  }
  if (rows.length === 0) throw new Error("No usable exam rows found.");
  return rows;
}

function paperKeyPart(value: string) {
  return value.toUpperCase().replace(/^0+(?=\d+$)/, "");
}

function timetableIssues(sheet: any) {
  const columns = timetableColumns(sheet);
  const dates = new Set<number>();
  const groups = new Map<string, number[]>();
  const duplicates = new Set<number>();
  const last = usedLastRow(sheet);
  for (let row = columns.firstPaper; row <= last; row++) {
    const code = clean(sheet.cell(row, columns.code).value());
    const paper = clean(sheet.cell(row, columns.paperNo).value());
    // Ignore empty template rows, even when they have borders or total formulas.
    if (!code && !paper && !clean(sheet.cell(row, columns.subjectName).value())) continue;
    if (!clean(sheet.cell(row, columns.date).value())) dates.add(row);
    if (!code || !paper) continue;
    // Excel may store the same paper number as 1, "1" or "01".
    const key = JSON.stringify([paperKeyPart(code), paperKeyPart(paper)]);
    const rows = groups.get(key) ?? [];
    rows.push(row);
    groups.set(key, rows);
  }
  for (const rows of groups.values()) {
    if (rows.length > 1) for (const row of rows) duplicates.add(row);
  }
  return { columns, dates, duplicates, affected: new Set([...dates, ...duplicates]) };
}

const TIMETABLE_ALERT = "FFAC2832";
const LEGACY_PAPER_ALERT = "FF68358B"; // Clear old purple highlights when rerunning Step 1.
const CHECK_ROW = "FFFFE1D9";
const UNDATED = "Missing date";
const CHECK_DATES = "Check highlighted rows on Exam Dates";
const REPEAT_STEP = "Correct the original timetable and run Step 1 again before entering teacher availability.";



type LegendEntry = [string, string, string?];

// Keep the colour sample in A, a literal equals sign in B and the text in C.
// Only the text spans additional columns, so it stays readable without widening the table.
function writeLegend(sheet: any, row: number, entries: LegendEntry[], note = "") {
  const ink = { rgb: "FF214840" };
  setText(sheet, row, 1, "Legend");
  sheet.cell(row, 1).style("bold", true).style("fontColor", ink).style("fontSize", 12);
  sheet.row(row).height(note ? 40 : 25);
  sheet.range("A" + row + ":J" + row).style("verticalAlignment", CENTER);
  if (note) {
    sheet.range("C" + row + ":J" + row).merged(true).style("wrapText", true).style("bold", true);
    setText(sheet, row, 3, note);
  }
  entries.forEach(([code, text, colour], i) => {
    const r = row + i + 1;
    sheet.row(r).height(23);
    const cells = sheet.range("A" + r + ":J" + r);
    cells.style("verticalAlignment", CENTER).style("fontSize", 11);
    if (colour) setFill(sheet.cell(r, 1), colour);
    if (code) setText(sheet, r, 1, code);
    sheet.range("A" + r + ":B" + r).style("horizontalAlignment", CENTER).style("bold", true);
    setText(sheet, r, 2, "=");
    sheet.range("C" + r + ":J" + r).merged(true).style("horizontalAlignment", "left").style("wrapText", true);
    setText(sheet, r, 3, text);
  });
}

const examLegend: LegendEntry[] = [
  ["", "Missing exam date or duplicate subject code and paper number", TIMETABLE_ALERT],
  ["", "Row containing a timetable error", CHECK_ROW],
  ["", "Enter the number of invigilators required", YELLOW]
];

function lastExamDataRow(sheet: any, columns: ReturnType<typeof timetableColumns>) {
  for (let r = usedLastRow(sheet); r >= columns.firstPaper; r--) {
    if ([columns.date, columns.code, columns.paperNo, columns.subjectName].some(c => clean(sheet.cell(r, c).value()))) return r;
  }
  return columns.detail;
}

// Some iEXAMS files specify a border ID without applyBorder. When the
// formatting library edits a fill it can drop those edges. Keep any custom
// sides that survive and restore only missing lines on the paper grid.
function restorePaperBorders(cell: any) {
  const borders = cell.style("border");
  for (const side of ["left", "right", "top", "bottom"]) {
    if (!borders[side]?.style) cell.style(side + "BorderStyle", "thin");
  }
}

function markTimetable(sheet: any, issues: ReturnType<typeof timetableIssues>) {
  const { columns, dates, duplicates, affected } = issues;
  if (!affected.size) return;
  // Keep the highlighted identifiers and their wrapped headings readable.
  for (const col of [columns.code, columns.paperNo]) {
    sheet.column(col).width(Math.max(sheet.column(col).width() || 0, 11));
  }
  const helpers = helperColumns(sheet, columns.header);
  const lastInput = helpers.invigilators - 1;
  const legendRow = lastExamDataRow(sheet, columns) + 2;
  writeLegend(sheet, legendRow, examLegend,
    affected.size + (affected.size === 1 ? " row to check. " : " rows to check. ") + REPEAT_STEP);
  function flag(row: number, column: number) {
    const cell = sheet.cell(row, column);
    setFill(cell, TIMETABLE_ALERT);
    cell.style("fontColor", { rgb: "FFFFFFFF" }).style("bold", true);
  }
  for (const row of affected) {
    // Keep the three yellow staffing fields recognisable.
    setFill(sheet.range("A" + row + ":" + columnName(lastInput) + row), CHECK_ROW);
    setFill(sheet.range(columnName(helpers.duration) + row + ":" + columnName(helpers.duration + 2) + row), CHECK_ROW);
    if (dates.has(row)) flag(row, columns.date);
    if (duplicates.has(row)) {
      flag(row, columns.code);
      flag(row, columns.paperNo);
    }
    for (let col = 1; col <= lastInput; col++) restorePaperBorders(sheet.cell(row, col));
  }
}

function examLegendRow(sheet: any, firstPaper: number) {
  for (let row = usedLastRow(sheet); row >= firstPaper; row--) {
    if (sheet.cell(row, 1).value() === "Legend" && sheet.cell(row + 1, 2).value() === "=" &&
        sheet.cell(row + 1, 3).value() === examLegend[0][1]) return row;
  }
  return 0;
}

// Allow a corrected Step 1 file to be submitted to Step 1 again. Remove only
// our warning colours and bands before rebuilding the session columns.
function clearTimetableWarnings(sheet: any) {
  const columns = timetableColumns(sheet);
  const helpers = helperColumns(sheet, columns.header);
  if (!helpers.invigilators || !helpers.duration) return;
  const start = sheet.cell("G1").value() === "Missing exam date" ? 7 : helpers.invigilators;
  if (sheet.cell(1, start).value() === "Missing exam date" &&
      sheet.cell(2, start).value() === "Duplicate subject code and paper number") {
    clearLegacyLegend(sheet, start);
  } else {
    // Remove our footer before parsing a workbook submitted to Step 1 again.
    const legend = examLegendRow(sheet, columns.firstPaper);
    if (!legend) return;
    for (let row = legend; row <= legend + examLegend.length; row++) {
      sheet.range("C" + row + ":J" + row).merged(false);
      sheet.range("A" + row + ":J" + row).clear();
      setFill(sheet.cell(row, 1));
    }
  }
  clearTimetableColours(sheet, helpers.duration, columns.firstPaper, lastExamDataRow(sheet, columns));
}

function clearLegacyLegend(sheet: any, start: number) {
  const right = start === 7 ? "P" : columnName(start + 7);
  for (const area of [columnName(start) + "1:" + columnName(start + 2) + "1",
    columnName(start) + "2:" + columnName(start + 2) + "2", columnName(start + 3) + "1:" + right + "2"]) {
    const band = sheet.range(area);
    band.merged(false).clear();
    setFill(band);
  }
  if (start === 7) {
    for (const n of [1, 2]) {
      sheet.range("A" + n + ":F" + n).merged(false);
      sheet.range("A" + n + ":P" + n).merged(true);
    }
  }
}

function clearTimetableColours(sheet: any, durationColumn: number, firstPaper: number, last: number) {
  for (let r = firstPaper; r <= last; r++) {
    for (let c = 1; c <= durationColumn + 2; c++) {
      const cell = sheet.cell(r, c);
      const color = cell.style("fill")?.color?.rgb?.slice(-6);
      restorePaperBorders(cell);
      if (!color) continue;
      if (color === CHECK_ROW.slice(-6)) setFill(cell);
      if (color === TIMETABLE_ALERT.slice(-6) || color === LEGACY_PAPER_ALERT.slice(-6)) {
        setFill(cell);
        cell.style("fontColor", { rgb: BLACK }).style("bold", false);
      }
    }
  }
}

function ensureCombinedExamDatesSheet(workbook: any) {
  const firstSheet = workbook.sheet(0);
  const columns = timetableColumns(firstSheet);
  const { header, detail, firstPaper } = columns;
  const existing = helperColumns(firstSheet, header);
  const helperStart = existing.invigilators || (columns.ecEnd || usedLastColumn(firstSheet)) + 1;
  const invigilatorStart = helperStart;
  const durationStart = helperStart + 3;
  const helperEnd = helperStart + 7;
  const existingExamDates = workbook.sheet("Exam Dates");
  if (existingExamDates && existingExamDates !== firstSheet) workbook.deleteSheet(existingExamDates);
  firstSheet.name("Exam Dates");

  for (const name of ["Unavailability", "Schedule", "Requirements"]) {
    const sheet = workbook.sheet(name);
    if (sheet) workbook.deleteSheet(sheet);
  }

  setText(firstSheet, header, invigilatorStart, "No. of Invigilators");
  setText(firstSheet, header, durationStart, "Duration of Papers");
  for (let column = invigilatorStart + 1; column <= helperEnd; column++) {
    if (column !== durationStart) setText(firstSheet, header, column, "");
  }
  setText(firstSheet, detail, invigilatorStart, "Normal");
  setText(firstSheet, detail, invigilatorStart + 1, "AA/Prompter");
  setText(firstSheet, detail, invigilatorStart + 2, "Standby");
  setText(firstSheet, detail, durationStart, "Session");
  setText(firstSheet, detail, durationStart + 1, "Normal");
  setText(firstSheet, detail, durationStart + 2, "AA");
  setText(firstSheet, detail, durationStart + 3, "");
  setText(firstSheet, detail, durationStart + 4, "");

  let examRows = 0;
  for (let row = firstPaper; row <= usedLastRow(firstSheet); row++) {
    const sourceDate = clean(firstSheet.cell(row, columns.date).value());
    const code = clean(firstSheet.cell(row, columns.code).value());
    const paperNo = clean(firstSheet.cell(row, columns.paperNo).value());
    const subjectName = clean(firstSheet.cell(row, columns.subjectName).value());
    if (!sourceDate && !code && !paperNo && !subjectName) continue;

    const normalMinutes = convertToMinutes(firstSheet.cell(row, columns.duration).value());
    const existingAaMinutes = convertToMinutes(firstSheet.cell(row, durationStart + 2).value());
    const aaMinutes = existingAaMinutes || defaultAaMinutes(normalMinutes);
    if (columns.total) firstSheet.cell(row, columns.total).formula(`SUM(${columnName(columns.total - 4)}${row}:${columnName(columns.total - 1)}${row})`);
    setText(firstSheet, row, durationStart, sessionFromTime(firstSheet.cell(row, columns.time).value(), row));
    setText(firstSheet, row, durationStart + 1, normalMinutes);
    setText(firstSheet, row, durationStart + 2, aaMinutes);
    setText(firstSheet, row, durationStart + 3, "");
    setText(firstSheet, row, durationStart + 4, "");
    examRows++;
  }

  if (examRows === 0) throw new Error("No exam rows found in the combined examination timetable input.");
  const lastExamRow = lastExamDataRow(firstSheet, columns);
  const invigilatorHeader = `${columnName(invigilatorStart)}${header}:${columnName(invigilatorStart + 2)}${header}`;
  const durationHeader = `${columnName(durationStart)}${header}:${columnName(durationStart + 2)}${header}`;
  firstSheet.range(invigilatorHeader).merged(true);
  firstSheet.range(durationHeader).merged(true);
  firstSheet.range(`${columnName(invigilatorStart)}${header}:${columnName(durationStart + 2)}${detail}`).style("bold", true).style("fontFamily", "Aptos Narrow").style("fontSize", 11).style("horizontalAlignment", CENTER);
  applyBorder(firstSheet.range(`${columnName(invigilatorStart)}${header}:${columnName(durationStart + 2)}${detail}`));
  setFill(firstSheet.range(`${columnName(invigilatorStart)}${header}:${columnName(durationStart + 2)}${detail}`), HEADER_GREY);
  setFill(firstSheet.range(`${columnName(invigilatorStart)}${firstPaper}:${columnName(invigilatorStart + 2)}${lastExamRow}`), YELLOW);
  applyBorder(firstSheet.range(`${columnName(invigilatorStart)}${firstPaper}:${columnName(invigilatorStart + 2)}${lastExamRow}`));
  firstSheet.range(`${columnName(durationStart)}${firstPaper}:${columnName(durationStart + 2)}${lastExamRow}`).style("fontFamily", "Aptos Narrow").style("fontSize", 11).style("horizontalAlignment", CENTER);
  applyBorder(firstSheet.range(`${columnName(durationStart)}${firstPaper}:${columnName(durationStart + 2)}${lastExamRow}`));
  return firstSheet;
}

export async function createCombinedStepOneOutput(combinedTimetableBuffer: Buffer) {
  const workbook = await XlsxPopulate.fromDataAsync(combinedTimetableBuffer);
  clearTimetableWarnings(workbook.sheet(0));
  ensureCombinedExamDatesSheet(workbook);
  const normalized = await outputWorkbook(workbook);
  return createUnavailabilitySheet(normalized);
}

function setGridBase(sheet: any, lastColumn: number, labelColumn: number, firstGroupColumn: number, includeSummary: boolean, lastRow: number) {
  const lastColumnName = columnName(lastColumn);
  sheet.range(`A1:${lastColumnName}${lastRow}`).style("fontFamily", "Aptos Narrow").style("fontSize", 11);
  if (includeSummary) {
    // Fit the bold Aptos Narrow headings on at most two lines. Leave room
    // for a longer name or teaching subject without widening numeric totals.
    const widths = [11, 8.75, 8.75, 7.5, 6.5, 11, 8.25, 8, 8.5, 8.5, 11.5];
    for (let col = 1; col <= 3; col++) {
      for (let row = 6; row <= lastRow; row++) {
        const text = clean(sheet.cell(row, col).value());
        const longest = Math.max(...text.split(" ").map(word => word.length));
        const needed = Math.max(longest, Math.ceil(text.length / 2)) + 1;
        widths[col - 1] = Math.max(widths[col - 1], Math.min(needed, col === 1 ? 22 : 16));
      }
    }
    widths.forEach((width, i) => sheet.column(i + 1).width(width));
    sheet.range(`A6:C${lastRow}`).style("wrapText", true).style("verticalAlignment", CENTER);
  } else {
    sheet.column("A").width(24.66);
    sheet.column("B").width(17.44);
    sheet.column("C").width(13);
  }
  sheet.column(labelColumn).width(13);
  for (let col = firstGroupColumn; col <= lastColumn; col++) {
    sheet.column(col).width(includeSummary ? sessionWidth(sheet, col) : 18);
  }
  [1, 2].forEach((row) => sheet.row(row).height(24));
  sheet.row(3).height(includeSummary ? 2 * SCHEDULE_LINE : 54);
  sheet.row(4).height(includeSummary ? 3 * SCHEDULE_LINE : 72);
  setFill(sheet.range(`A1:${includeSummary ? "J4" : "C4"}`), BLACK);
  sheet.range(`${columnName(labelColumn)}1:${columnName(labelColumn)}4`).style("bold", true).style("fontFamily", "Arial").style("fontSize", 9).style("wrapText", true).style("verticalAlignment", CENTER);
  sheet.range(`${columnName(firstGroupColumn)}1:${columnName(lastColumn)}4`).style("fontFamily", "Arial").style("fontSize", 9).style("wrapText", true).style("verticalAlignment", CENTER);
  sheet.range(`${columnName(firstGroupColumn)}1:${columnName(lastColumn)}1`).style("horizontalAlignment", CENTER);
  sheet.range(`${columnName(firstGroupColumn)}2:${columnName(lastColumn)}3`).style("horizontalAlignment", "left");
  sheet.range(`${columnName(firstGroupColumn)}4:${columnName(lastColumn)}4`).style("horizontalAlignment", CENTER);
  sheet.range("A5:C5").style("bold", true);
  if (includeSummary) sheet.range("D5:K5").style("bold", true).style("wrapText", true);
  applyBorder(sheet.range(`A5:${includeSummary ? "K" : "C"}${lastRow}`));
  applyBorder(sheet.range(`${columnName(labelColumn)}1:${lastColumnName}4`));
}

export async function createUnavailabilitySheet(examDatesBuffer: Buffer) {
  const workbook = await XlsxPopulate.fromDataAsync(examDatesBuffer);
  const examSheet = workbook.sheet("Exam Dates");
  if (!examSheet) throw new Error("The input workbook must contain a sheet named 'Exam Dates'.");
  for (const name of ["Unavailability", "Schedule", "Requirements"]) {
    const sheet = workbook.sheet(name);
    if (sheet) workbook.deleteSheet(sheet);
  }
  const issues = timetableIssues(examSheet);
  const examRows = collectExamRows(examSheet);
  markTimetable(examSheet, issues);
  const groups: Group[] = [];
  for (const exam of examRows) {
    let group = groups.find((item) => item.date === exam.date && item.session === exam.session);
    if (!group) {
      group = { date: exam.date, session: exam.session, papers: [], subjects: [] };
      groups.push(group);
    }
    group.papers.push(exam.paper);
    group.subjects.push(exam.subjectName);
  }

  const unavailability = workbook.addSheet("Unavailability");
  const lastColumn = 4 + groups.length;
  setText(unavailability, 1, 4, "Date");
  setText(unavailability, 2, 4, "Session");
  setText(unavailability, 3, 4, "Subject Code");
  setText(unavailability, 4, 4, "Subject Name");
  setText(unavailability, 5, 1, "Name");
  setText(unavailability, 5, 2, "Teaching Subject");
  setText(unavailability, 5, 3, "Teaching classes");
  // Pre-format space for 100 teachers. Step 2 reads every named row, including rows added below.
  const templateLastRow = 105;
  groups.forEach((group, index) => {
    const column = 5 + index;
    setText(unavailability, 1, column, group.date);
    setText(unavailability, 2, column, group.session);
    setText(unavailability, 3, column, group.papers.join(", "));
    setText(unavailability, 4, column, joinDeduped(group.subjects));
  });
  setGridBase(unavailability, lastColumn, 4, 5, false, templateLastRow);
  if (issues.affected.size) {

    groups.forEach((group, index) => {
      if (group.date === UNDATED) {
        const cell = unavailability.cell(1, index + 5);
        setFill(cell, TIMETABLE_ALERT);
        cell.style("fontColor", { rgb: "FFFFFFFF" }).style("bold", true);
      }
    });
  }
  if (lastColumn >= 6) {
    for (let col = 6; col <= lastColumn; col++) unavailability.column(col).width(13);
  }
  [1, 2].forEach((row) => unavailability.row(row).height(19.2));
  unavailability.row(3).height(43.2);
  unavailability.row(4).height(57.6);
  setFill(unavailability.range(`A6:C${templateLastRow}`), YELLOW);
  applyBorder(unavailability.range(`A6:C${templateLastRow}`));
  if (lastColumn >= 5) {
    applyBorder(unavailability.range(`E1:${columnName(lastColumn)}4`));
    setFill(unavailability.range(`E6:${columnName(lastColumn)}${templateLastRow}`), YELLOW);
    applyBorder(unavailability.range(`E6:${columnName(lastColumn)}${templateLastRow}`));
  }
  return outputWorkbook(workbook);
}

// Keep this map explicit: a partial word match could block unrelated subjects.
const SUBJECT_ALIASES: Record<string, string> = {
  MATH: "MATHEMATICS", MATHS: "MATHEMATICS",
  GP: "GENERAL PAPER", "ENGLISH GENERAL PAPER": "GENERAL PAPER",
  LIT: "LITERATURE IN ENGLISH", LITERATURE: "LITERATURE IN ENGLISH",
  "ENGLISH LITERATURE": "LITERATURE IN ENGLISH", "ENG LIT": "LITERATURE IN ENGLISH",
  BIO: "BIOLOGY", CHEM: "CHEMISTRY", PHY: "PHYSICS", PHYS: "PHYSICS",
  GEOG: "GEOGRAPHY", HIST: "HISTORY",
  ECON: "ECONOMICS", ECONS: "ECONOMICS", PE: "PHYSICAL EDUCATION",
  "F MATH": "FURTHER MATHEMATICS", "F MATHS": "FURTHER MATHEMATICS",
  "FURTHER MATHS": "FURTHER MATHEMATICS", "FURTHER MATH": "FURTHER MATHEMATICS",
  CL: "CHINESE LANGUAGE", ML: "MALAY LANGUAGE", TL: "TAMIL LANGUAGE",
  CLL: "CHINESE LANGUAGE & LITERATURE", MLL: "MALAY LANGUAGE & LITERATURE",
  TLL: "TAMIL LANGUAGE & LITERATURE", KI: "KNOWLEDGE & INQUIRY"
};

function normalizeSubject(value: string) {
  const key = value.toUpperCase().replace(/\./g, "").replace(/\(REVISED\)/g, "")
    .replace(/\bH[123]\b/g, "").replace(/\bAND\b|&/g, " & ").replace(/\s+/g, " ").trim();
  return SUBJECT_ALIASES[key] ?? key;
}

function subjectTokens(value: string) {
  const tokens = new Set<string>();
  for (const part of value.split(/[,;/\n]+/)) {
    const norm = normalizeSubject(part);
    if (!norm || norm === "OTHERS" || norm === "OTHER") continue;
    tokens.add(norm);
  }
  return tokens;
}

function teachesSubject(inv: Invigilator, subject: string) {
  return subject.split(",").some(part => inv.subjectTokens.has(normalizeSubject(part)));
}

function getDoubleDays(inv: Invigilator) {
  let count = 0;
  for (const sessions of inv.dateSessions.values()) if (sessions.has("AM") && sessions.has("PM")) count++;
  return count;
}

function dutyMinutes(paper: Paper, duty: Duty) {
  if (duty === "I") return paper.normalMinutes;
  if (duty === "AA") return paper.aaMinutes;
  return 0;
}

function addAssignment(inv: Invigilator, paper: Paper, duty: Duty) {
  inv.assignments.set(paper.column, duty);
  inv.counts[duty]++;
  inv.minutes += dutyMinutes(paper, duty);
  if (paper.session === "AM") inv.amCount++;
  if (paper.session === "PM") inv.pmCount++;
  if (!inv.dateSessions.has(paper.date)) inv.dateSessions.set(paper.date, new Set());
  inv.dateSessions.get(paper.date)!.add(paper.session);
}

function rebuildDateSessions(inv: Invigilator, paperByColumn: Map<number, Paper>) {
  inv.dateSessions = new Map();
  for (const column of inv.assignments.keys()) {
    const paper = paperByColumn.get(column)!;
    if (!inv.dateSessions.has(paper.date)) inv.dateSessions.set(paper.date, new Set());
    inv.dateSessions.get(paper.date)!.add(paper.session);
  }
}

function removeAssignment(inv: Invigilator, paper: Paper, duty: Duty, paperByColumn: Map<number, Paper>) {
  inv.assignments.delete(paper.column);
  inv.counts[duty]--;
  inv.minutes -= dutyMinutes(paper, duty);
  if (paper.session === "AM") inv.amCount--;
  if (paper.session === "PM") inv.pmCount--;
  rebuildDateSessions(inv, paperByColumn);
}

function canAssign(inv: Invigilator, paper: Paper) {
  return !inv.unavailableColumns.has(paper.unavailabilityColumn) && !inv.assignments.has(paper.column);
}

function findHeaderColumn(sheet: any, row: number, header: string) {
  for (let column = 1; column <= usedLastColumn(sheet); column++) {
    if (clean(sheet.cell(row, column).value()).toLowerCase() === header.toLowerCase()) return column;
  }
  throw new Error(`Could not find '${header}' in row ${row} of sheet '${sheet.name()}'.`);
}

function lastPopulatedHeaderColumn(sheet: any, firstColumn: number) {
  for (let column = usedLastColumn(sheet); column >= firstColumn; column--) {
    for (let row = 1; row <= 4; row++) {
      if (clean(sheet.cell(row, column).value())) return column;
    }
  }
  return firstColumn - 1;
}

function lastNamedRow(sheet: any) {
  for (let row = usedLastRow(sheet); row >= 6; row--) {
    if (clean(sheet.cell(row, 1).value())) return row;
  }
  throw new Error(`No invigilators found in '${sheet.name()}'.`);
}

// One line of the template's 11 pt Aptos Narrow text, including Excel's leading.
const SCHEDULE_LINE = 18;

// A session may group several papers. Widen only the affected columns
// so that codes fit in two lines and subject names fit in three.
function sessionWidth(sheet: any, col: number) {
  const codes = clean(sheet.cell(3, col).value()).split(/,\s*/);
  const words = clean(sheet.cell(4, col).value()).split(" ");
  let width = Math.max(18, Math.ceil(codes.length / 2) * 9);
  // Estimate wrapped Arial 9 text in Excel column-width units.
  const lengths = words.map(word => Math.ceil(word.length * 1.2));
  for (; width < 255; width++) {
    let lines = 1, used = 0;
    for (const n of lengths) {
      if (used && used + 1 + n > width - 1) { lines++; used = 0; }
      used += (used ? 1 : 0) + n;
      if (used > width - 1) { lines = 4; break; }
    }
    if (lines <= 3) break;
  }
  return Math.min(width, 255);
}

function setScheduleHeader(sheet: any) {
  const dark = "FF214840", white = "FFFFFFFF";
  const title = sheet.range("A1:K4").merged(true);
  setFill(title, dark);
  title.style("horizontalAlignment", CENTER).style("verticalAlignment", CENTER)
    .style("fontColor", { rgb: white }).style("fontSize", 18).style("bold", true);
  setText(sheet, 1, 1, "INVIGILATION DUTY SCHEDULE");
  sheet.row(5).height(2 * SCHEDULE_LINE);
  sheet.range("A5:K5").style("verticalAlignment", CENTER).style("wrapText", true);
  sheet.range("D5:K5").style("horizontalAlignment", CENTER);
}

function createScheduleSheet(workbook: any, unavailability: any) {
  const existing = workbook.sheet("Schedule");
  if (existing) workbook.deleteSheet(existing);
  const schedule = workbook.addSheet("Schedule");
  const unavLabelColumn = findHeaderColumn(unavailability, 3, "Subject Code");
  const unavFirst = unavLabelColumn + 1;
  const unavLast = lastPopulatedHeaderColumn(unavailability, unavFirst);
  const lastColumn = 12 + Math.max(0, unavLast - unavFirst + 1);
  const lastTeacherRow = lastNamedRow(unavailability);
  const lastColumnName = columnName(lastColumn);
  for (let row = 1; row <= lastTeacherRow; row++) {
    for (let col = 1; col <= 3; col++) setText(schedule, row, col, unavailability.cell(row, col).value());
  }
  const headings = [
    "Normal duties", "AA duties", "Total duties (I + AA)", "Standby duties",
    "Duty minutes", "AM sessions", "PM sessions", "Double-duty days"
  ];
  headings.forEach((heading, i) => setText(schedule, 5, 4 + i, heading));
  setText(schedule, 1, 12, "Date");
  setText(schedule, 2, 12, "Session");
  setText(schedule, 3, 12, "Subject Code");
  setText(schedule, 4, 12, "Subject Name");
  for (let unavCol = unavFirst; unavCol <= unavLast; unavCol++) {
    const dest = 13 + (unavCol - unavFirst);
    for (let row = 1; row <= 4; row++) setText(schedule, row, dest, unavailability.cell(row, unavCol).value());
  }
  setGridBase(schedule, lastColumn, 12, 13, true, lastTeacherRow);
  schedule.range(`D5:K${lastTeacherRow}`).style("wrapText", true).style("verticalAlignment", CENTER);
  const dutyGrid = schedule.range(`M6:${lastColumnName}${lastTeacherRow}`);
  dutyGrid.style("horizontalAlignment", CENTER).style("verticalAlignment", CENTER);
  applyBorder(dutyGrid);
  setScheduleHeader(schedule);
  return schedule;
}

function collectPapers(examDates: any, schedule: any, unavailability: any) {
  const reqByCode = new Map<string, any>();
  const columns = timetableColumns(examDates);
  const helpers = helperColumns(examDates, columns.header);
  const invigilatorStart = helpers.invigilators || 16;
  const durationStart = helpers.duration || 19;
  for (let row = columns.firstPaper; row <= usedLastRow(examDates); row++) {
    const sourceCode = clean(examDates.cell(row, columns.code).value());
    const paperNo = clean(examDates.cell(row, columns.paperNo).value());
    const code = sourceCode && paperNo ? `${sourceCode}/${paperNo}` : "";
    if (!code) continue;
    reqByCode.set(code, {
      normalRequired: asInt(examDates.cell(row, invigilatorStart).value()),
      aaRequired: asInt(examDates.cell(row, invigilatorStart + 1).value()),
      standbyRequired: asInt(examDates.cell(row, invigilatorStart + 2).value()),
      normalMinutes: asInt(examDates.cell(row, durationStart + 1).value()),
      aaMinutes: asInt(examDates.cell(row, durationStart + 2).value())
    });
  }
  const scheduleFirst = findHeaderColumn(schedule, 3, "Subject Code") + 1;
  const unavFirst = findHeaderColumn(unavailability, 3, "Subject Code") + 1;
  const unavByKey = new Map<string, number>();
  for (let col = unavFirst; col <= usedLastColumn(unavailability); col++) {
    const key = `${clean(unavailability.cell(1, col).value())}|${clean(unavailability.cell(2, col).value()).toUpperCase()}|${clean(unavailability.cell(3, col).value())}`;
    if (key !== "||") unavByKey.set(key, col);
  }
  const papers: Paper[] = [];
  for (let col = scheduleFirst; col <= usedLastColumn(schedule); col++) {
    const codeText = clean(schedule.cell(3, col).value());
    if (!codeText) continue;
    const date = clean(schedule.cell(1, col).value());
    const session = clean(schedule.cell(2, col).value()).toUpperCase();
    const subject = clean(schedule.cell(4, col).value());
    let requiredI = 0;
    let requiredAA = 0;
    let requiredS = 0;
    let normalMinutes = 0;
    let aaMinutes = 0;
    for (const code of codeText.split(",")) {
      const trimmed = code.trim();
      if (!trimmed) continue;
      const info = reqByCode.get(trimmed);
      if (!info) throw new Error(`Could not find requirements for paper '${trimmed}'.`);
      requiredI += info.normalRequired;
      requiredAA += info.aaRequired;
      requiredS += info.standbyRequired;
      normalMinutes = Math.max(normalMinutes, info.normalMinutes);
      aaMinutes = Math.max(aaMinutes, info.aaMinutes);
    }
    if (aaMinutes === 0) aaMinutes = normalMinutes;
    const unavKey = `${date}|${session}|${codeText}`;
    papers.push({
      column: col,
      unavailabilityColumn: unavByKey.get(unavKey) ?? unavFirst + (col - scheduleFirst),
      date,
      code: codeText,
      subject,
      session,
      required: { I: requiredI, AA: requiredAA, S: requiredS },
      normalMinutes,
      aaMinutes
    });
  }
  return papers;
}

function collectInvigilators(schedule: any, unavailability: any) {
  const unavRowByName = new Map<string, number>();
  for (let row = 6; row <= lastNamedRow(unavailability); row++) {
    const name = clean(unavailability.cell(row, 1).value());
    if (name) unavRowByName.set(name, row);
  }
  const invigilators: Invigilator[] = [];
  for (let row = 6; row <= lastNamedRow(schedule); row++) {
    const name = clean(schedule.cell(row, 1).value());
    if (!name || !unavRowByName.has(name)) continue;
    const unavRow = unavRowByName.get(name)!;
    const unavailableColumns = new Set<number>();
    for (let col = 1; col <= usedLastColumn(unavailability); col++) {
      if (clean(unavailability.cell(unavRow, col).value()).toUpperCase() === "X") unavailableColumns.add(col);
    }
    const subjectText = clean(unavailability.cell(unavRow, 2).value()) || clean(schedule.cell(row, 2).value());
    invigilators.push({
      row,
      name,
      subjectTokens: subjectTokens(subjectText),
      unavailableColumns,
      assignments: new Map(),
      counts: { I: 0, AA: 0, S: 0 },
      minutes: 0,
      amCount: 0,
      pmCount: 0,
      dateSessions: new Map()
    });
  }
  return invigilators;
}

function buildTargets(papers: Paper[], invigilators: Invigilator[]) {
  const targets: Record<string, Map<string, number>> = {};
  for (const duty of ["I", "AA", "S", "NormalAA"]) {
    let total = 0;
    for (const paper of papers) total += duty === "NormalAA" ? paper.required.I + paper.required.AA : paper.required[duty as Duty];
    const base = Math.floor(total / invigilators.length);
    const extra = total % invigilators.length;
    targets[duty] = new Map(invigilators.map((inv, index) => [inv.name, base + (index < extra ? 1 : 0)]));
  }
  return targets;
}

function score(inv: Invigilator, paper: Paper, duty: Duty, targets: Record<string, Map<string, number>>, targetMinutes: number) {
  const normalAaTarget = targets.NormalAA.get(inv.name) ?? 0;
  const aaTarget = targets.AA.get(inv.name) ?? 0;
  const standbyTarget = targets.S.get(inv.name) ?? 0;
  const currentNormalAa = inv.counts.I + inv.counts.AA;
  let projectedNormalAa = currentNormalAa + (duty === "I" || duty === "AA" ? 1 : 0);
  let projectedAa = inv.counts.AA + (duty === "AA" ? 1 : 0);
  const projectedStandby = inv.counts.S + (duty === "S" ? 1 : 0);
  let normalAaBelowRank = 10000 - Math.max(0, normalAaTarget - currentNormalAa);
  let normalAaAboveAfter = Math.max(0, projectedNormalAa - normalAaTarget);
  let aaBelowRank = 10000 - Math.max(0, aaTarget - inv.counts.AA);
  let aaAboveAfter = Math.max(0, projectedAa - aaTarget);
  const standbyBelowRank = 10000 - Math.max(0, standbyTarget - inv.counts.S);
  const standbyAboveAfter = Math.max(0, projectedStandby - standbyTarget);
  const projectedMinutes = inv.minutes + dutyMinutes(paper, duty);
  const doubleAfter = inv.dateSessions.has(paper.date) && !inv.dateSessions.get(paper.date)!.has(paper.session) ? 1 : 0;
  const subjectConflict = teachesSubject(inv, paper.subject) ? 1 : 0;
  const minuteDelta = Math.round(Math.abs(projectedMinutes - targetMinutes));
  if (duty === "S") {
    normalAaBelowRank = 0;
    normalAaAboveAfter = 0;
    projectedNormalAa = 0;
    aaBelowRank = 0;
    aaAboveAfter = 0;
    projectedAa = 0;
  }
  return [
    subjectConflict * 5,
    normalAaBelowRank,
    normalAaAboveAfter * 40,
    projectedNormalAa,
    aaBelowRank,
    aaAboveAfter * 40,
    projectedAa,
    duty === "S" ? 0 : projectedMinutes,
    doubleAfter * 5,
    standbyBelowRank,
    standbyAboveAfter * 40,
    projectedStandby,
    minuteDelta
  ].map((number) => String(number).padStart(8, "0")).concat(inv.name).join("|");
}

function makeSchedule(papers: Paper[], invigilators: Invigilator[], targetMinutes: number) {
  const targets = buildTargets(papers, invigilators);
  const shortages: Array<{ code: string; duty: Duty; required: number; assigned: number }> = [];
  for (const duty of ["AA", "I", "S"] as Duty[]) {
    const ordered = papers
      .filter((paper) => paper.required[duty] > 0)
      .sort((a, b) => invigilators.filter((inv) => canAssign(inv, a)).length - invigilators.filter((inv) => canAssign(inv, b)).length || b.required[duty] - a.required[duty] || a.date.localeCompare(b.date) || a.session.localeCompare(b.session) || a.code.localeCompare(b.code));
    for (const paper of ordered) {
      let assigned = 0;
      for (let slot = 0; slot < paper.required[duty]; slot++) {
        const candidates = invigilators.filter((inv) => canAssign(inv, paper));
        if (candidates.length === 0) break;
        candidates.sort((a, b) => score(a, paper, duty, targets, targetMinutes).localeCompare(score(b, paper, duty, targets, targetMinutes)));
        addAssignment(candidates[0], paper, duty);
        assigned++;
      }
      if (assigned !== paper.required[duty]) shortages.push({ code: paper.code, duty, required: paper.required[duty], assigned });
    }
  }
  return shortages;
}

function countRange(values: number[]) {
  return values.length ? Math.max(...values) - Math.min(...values) : 0;
}

function scheduleObjective(invigilators: Invigilator[], targetMinutes: number) {
  const normalAa = invigilators.map((inv) => inv.counts.I + inv.counts.AA);
  const aa = invigilators.map((inv) => inv.counts.AA);
  const standby = invigilators.map((inv) => inv.counts.S);
  const minutes = invigilators.map((inv) => inv.minutes);
  const doubleTotal = invigilators.reduce((sum, inv) => sum + getDoubleDays(inv), 0);
  const minuteSquares = invigilators.reduce((sum, inv) => sum + (inv.minutes - targetMinutes) * (inv.minutes - targetMinutes), 0);
  return [
    countRange(normalAa),
    countRange(aa),
    doubleTotal,
    countRange(standby),
    countRange(minutes),
    Math.round(minuteSquares)
  ].map((number, index) => String(number).padStart(index === 5 ? 16 : 8, "0")).join("|");
}

function improveByTransfer(invigilators: Invigilator[], paperByColumn: Map<number, Paper>, targetMinutes: number) {
  for (let iteration = 0; iteration < 1200; iteration++) {
    const current = scheduleObjective(invigilators, targetMinutes);
    let changed = false;
    const highList = [...invigilators].sort((a, b) => (b.counts.I + b.counts.AA) - (a.counts.I + a.counts.AA) || b.counts.AA - a.counts.AA || getDoubleDays(b) - getDoubleDays(a) || b.counts.S - a.counts.S || b.minutes - a.minutes || a.name.localeCompare(b.name));
    const lowList = [...invigilators].sort((a, b) => (a.counts.I + a.counts.AA) - (b.counts.I + b.counts.AA) || a.counts.AA - b.counts.AA || getDoubleDays(a) - getDoubleDays(b) || a.counts.S - b.counts.S || a.minutes - b.minutes || a.name.localeCompare(b.name));
    for (const high of highList) {
      for (const low of lowList) {
        if (high.name === low.name) continue;
        if (high.counts.I + high.counts.AA <= low.counts.I + low.counts.AA + 1) continue;
        for (const column of [...high.assignments.keys()].sort((a, b) => a - b)) {
          const duty = high.assignments.get(column)!;
          if (duty !== "I" && duty !== "AA") continue;
          const paper = paperByColumn.get(column)!;
          if (!canAssign(low, paper) || teachesSubject(low, paper.subject)) continue;
          removeAssignment(high, paper, duty, paperByColumn);
          addAssignment(low, paper, duty);
          if (scheduleObjective(invigilators, targetMinutes) < current) {
            changed = true;
            break;
          }
          removeAssignment(low, paper, duty, paperByColumn);
          addAssignment(high, paper, duty);
        }
        if (changed) break;
      }
      if (changed) break;
    }
    if (!changed) break;
  }
}

function rebalanceStandby(invigilators: Invigilator[], papers: Paper[], paperByColumn: Map<number, Paper>) {
  const original = invigilators.flatMap((inv) => [...inv.assignments.entries()]
    .filter(([, duty]) => duty === "S")
    .map(([column]) => ({ inv, paper: paperByColumn.get(column)! })));
  for (const { inv, paper } of original) removeAssignment(inv, paper, "S", paperByColumn);

  const standbyPapers = papers.filter((paper) => paper.required.S > 0);
  const totalRequired = standbyPapers.reduce((sum, paper) => sum + paper.required.S, 0);
  const base = Math.floor(totalRequired / invigilators.length);
  const extras = totalRequired % invigilators.length;

  type Edge = { to: number; rev: number; capacity: number };
  const solvePhase = (teacherCaps: number[], paperCaps: number[], excluded: Set<string>, allowSubjectConflict: boolean) => {
    const source = 0;
    const teacherStart = 1;
    const paperStart = teacherStart + invigilators.length;
    const sink = paperStart + standbyPapers.length;
    const graph: Edge[][] = Array.from({ length: sink + 1 }, () => []);
    const addEdge = (from: number, to: number, capacity: number) => {
      const forward: Edge = { to, rev: graph[to].length, capacity };
      const reverse: Edge = { to: from, rev: graph[from].length, capacity: 0 };
      graph[from].push(forward);
      graph[to].push(reverse);
      return forward;
    };
    teacherCaps.forEach((capacity, teacherIndex) => addEdge(source, teacherStart + teacherIndex, capacity));
    paperCaps.forEach((capacity, paperIndex) => addEdge(paperStart + paperIndex, sink, capacity));
    const assignmentEdges: Array<{ teacherIndex: number; paperIndex: number; edge: Edge }> = [];
    invigilators.forEach((inv, teacherIndex) => {
      const candidates = standbyPapers.map((paper, paperIndex) => ({ paper, paperIndex }))
        .filter(({ paper, paperIndex }) => paperCaps[paperIndex] > 0 && !excluded.has(`${teacherIndex}|${paperIndex}`) && canAssign(inv, paper) && (allowSubjectConflict || !teachesSubject(inv, paper.subject)))
        .sort((a, b) => {
          const aSessions = inv.dateSessions.get(a.paper.date);
          const bSessions = inv.dateSessions.get(b.paper.date);
          const aDouble = aSessions && !aSessions.has(a.paper.session) ? 1 : 0;
          const bDouble = bSessions && !bSessions.has(b.paper.session) ? 1 : 0;
          return aDouble - bDouble || a.paper.column - b.paper.column;
        });
      for (const { paperIndex } of candidates) {
        assignmentEdges.push({ teacherIndex, paperIndex, edge: addEdge(teacherStart + teacherIndex, paperStart + paperIndex, 1) });
      }
    });
    let flow = 0;
    while (true) {
      const previous: Array<{ node: number; edgeIndex: number } | null> = Array(graph.length).fill(null);
      const queue = [source];
      previous[source] = { node: source, edgeIndex: -1 };
      for (let index = 0; index < queue.length && previous[sink] === null; index++) {
        const node = queue[index];
        for (let edgeIndex = 0; edgeIndex < graph[node].length; edgeIndex++) {
          const edge = graph[node][edgeIndex];
          if (edge.capacity <= 0 || previous[edge.to] !== null) continue;
          previous[edge.to] = { node, edgeIndex };
          queue.push(edge.to);
          if (edge.to === sink) break;
        }
      }
      if (previous[sink] === null) break;
      for (let node = sink; node !== source;) {
        const step = previous[node]!;
        const edge = graph[step.node][step.edgeIndex];
        edge.capacity -= 1;
        graph[node][edge.rev].capacity += 1;
        node = step.node;
      }
      flow++;
    }
    return {
      flow,
      assignments: assignmentEdges.filter(({ edge }) => edge.capacity === 0).map(({ teacherIndex, paperIndex }) => ({ teacherIndex, paperIndex }))
    };
  };

  const attempt = (allowSubjectConflict: boolean) => {
    const baseResult = solvePhase(Array(invigilators.length).fill(base), standbyPapers.map((paper) => paper.required.S), new Set(), allowSubjectConflict);
    if (baseResult.flow !== base * invigilators.length) return null;
    const selected = [...baseResult.assignments];
    if (extras > 0) {
      const paperCounts = standbyPapers.map((_, paperIndex) => selected.filter((item) => item.paperIndex === paperIndex).length);
      const excluded = new Set(selected.map((item) => `${item.teacherIndex}|${item.paperIndex}`));
      const extraResult = solvePhase(Array(invigilators.length).fill(1), standbyPapers.map((paper, paperIndex) => paper.required.S - paperCounts[paperIndex]), excluded, allowSubjectConflict);
      if (extraResult.flow !== extras) return null;
      selected.push(...extraResult.assignments);
    }
    return selected;
  };

  const selected = attempt(false) ?? attempt(true);
  if (!selected || selected.length !== totalRequired) {
    for (const { inv, paper } of original) addAssignment(inv, paper, "S");
    return;
  }
  for (const { teacherIndex, paperIndex } of selected) addAssignment(invigilators[teacherIndex], standbyPapers[paperIndex], "S");
}

function improveStandbyDoubleDays(invigilators: Invigilator[], paperByColumn: Map<number, Paper>) {
  for (let iteration = 0; iteration < 1200; iteration++) {
    let changed = false;
    for (let firstIndex = 0; firstIndex < invigilators.length; firstIndex++) {
      const first = invigilators[firstIndex];
      const firstColumns = [...first.assignments.entries()].filter(([, duty]) => duty === "S").map(([column]) => column).sort((a, b) => a - b);
      for (let secondIndex = firstIndex + 1; secondIndex < invigilators.length; secondIndex++) {
        const second = invigilators[secondIndex];
        const secondColumns = [...second.assignments.entries()].filter(([, duty]) => duty === "S").map(([column]) => column).sort((a, b) => a - b);
        for (const firstColumn of firstColumns) {
          for (const secondColumn of secondColumns) {
            if (firstColumn === secondColumn) continue;
            const firstPaper = paperByColumn.get(firstColumn)!;
            const secondPaper = paperByColumn.get(secondColumn)!;
            if (!canAssign(first, secondPaper) || !canAssign(second, firstPaper)) continue;
            const conflictsBefore = Number(teachesSubject(first, firstPaper.subject)) + Number(teachesSubject(second, secondPaper.subject));
            const conflictsAfter = Number(teachesSubject(first, secondPaper.subject)) + Number(teachesSubject(second, firstPaper.subject));
            if (conflictsAfter > conflictsBefore) continue;
            const doubleBefore = getDoubleDays(first) + getDoubleDays(second);
            removeAssignment(first, firstPaper, "S", paperByColumn);
            removeAssignment(second, secondPaper, "S", paperByColumn);
            addAssignment(first, secondPaper, "S");
            addAssignment(second, firstPaper, "S");
            if (getDoubleDays(first) + getDoubleDays(second) < doubleBefore) {
              changed = true;
              break;
            }
            removeAssignment(first, secondPaper, "S", paperByColumn);
            removeAssignment(second, firstPaper, "S", paperByColumn);
            addAssignment(first, firstPaper, "S");
            addAssignment(second, secondPaper, "S");
          }
          if (changed) break;
        }
        if (changed) break;
      }
      if (changed) break;
    }
    if (!changed) break;
  }
}

function getDoubleDaysAfterSwap(inv: Invigilator, removeColumn: number, addColumn: number, paperByColumn: Map<number, Paper>) {
  const dateSessions = new Map<string, Set<string>>();
  for (const column of inv.assignments.keys()) {
    if (column === removeColumn) continue;
    const paper = paperByColumn.get(column)!;
    if (!dateSessions.has(paper.date)) dateSessions.set(paper.date, new Set());
    dateSessions.get(paper.date)!.add(paper.session);
  }
  const addedPaper = paperByColumn.get(addColumn)!;
  if (!dateSessions.has(addedPaper.date)) dateSessions.set(addedPaper.date, new Set());
  dateSessions.get(addedPaper.date)!.add(addedPaper.session);
  let count = 0;
  for (const sessions of dateSessions.values()) if (sessions.has("AM") && sessions.has("PM")) count++;
  return count;
}

function improveMinutesBySwap(invigilators: Invigilator[], paperByColumn: Map<number, Paper>, targetMinutes: number) {
  const maximumDoubleDays = invigilators.reduce((sum, inv) => sum + getDoubleDays(inv), 0);
  let currentMinutes = invigilators.map((inv) => inv.minutes);
  let currentRange = countRange(currentMinutes);
  let currentSquares = currentMinutes.reduce((sum, minutes) => sum + (minutes - targetMinutes) * (minutes - targetMinutes), 0);

  for (let iteration = 0; iteration < 1200; iteration++) {
    const currentDoubleDays = invigilators.reduce((sum, inv) => sum + getDoubleDays(inv), 0);
    let best: {
      firstIndex: number;
      secondIndex: number;
      firstColumn: number;
      secondColumn: number;
      duty: Duty;
      firstMinutes: number;
      secondMinutes: number;
      range: number;
      squares: number;
    } | null = null;

    for (let firstIndex = 0; firstIndex < invigilators.length; firstIndex++) {
      const first = invigilators[firstIndex];
      const firstAssignments = [...first.assignments.entries()].filter(([, duty]) => duty === "I" || duty === "AA").sort((a, b) => a[0] - b[0]);
      for (let secondIndex = firstIndex + 1; secondIndex < invigilators.length; secondIndex++) {
        const second = invigilators[secondIndex];
        const secondAssignments = [...second.assignments.entries()].filter(([, duty]) => duty === "I" || duty === "AA").sort((a, b) => a[0] - b[0]);
        for (const [firstColumn, firstDuty] of firstAssignments) {
          const firstPaper = paperByColumn.get(firstColumn)!;
          for (const [secondColumn, secondDuty] of secondAssignments) {
            if (firstDuty !== secondDuty || firstColumn === secondColumn) continue;
            const secondPaper = paperByColumn.get(secondColumn)!;
            if (!canAssign(first, secondPaper) || !canAssign(second, firstPaper)) continue;
            const conflictsBefore = Number(teachesSubject(first, firstPaper.subject)) + Number(teachesSubject(second, secondPaper.subject));
            const conflictsAfter = Number(teachesSubject(first, secondPaper.subject)) + Number(teachesSubject(second, firstPaper.subject));
            if (conflictsAfter > conflictsBefore) continue;

            const firstAfter = first.minutes - dutyMinutes(firstPaper, firstDuty) + dutyMinutes(secondPaper, firstDuty);
            const secondAfter = second.minutes - dutyMinutes(secondPaper, secondDuty) + dutyMinutes(firstPaper, secondDuty);
            let minimum = Number.POSITIVE_INFINITY;
            let maximum = Number.NEGATIVE_INFINITY;
            let squares = 0;
            for (let index = 0; index < currentMinutes.length; index++) {
              const minutes = index === firstIndex ? firstAfter : index === secondIndex ? secondAfter : currentMinutes[index];
              minimum = Math.min(minimum, minutes);
              maximum = Math.max(maximum, minutes);
              squares += (minutes - targetMinutes) * (minutes - targetMinutes);
            }
            const range = maximum - minimum;
            if (range > currentRange || (range === currentRange && squares >= currentSquares)) continue;

            const doubleDaysBefore = getDoubleDays(first) + getDoubleDays(second);
            const doubleDaysAfter = getDoubleDaysAfterSwap(first, firstColumn, secondColumn, paperByColumn) + getDoubleDaysAfterSwap(second, secondColumn, firstColumn, paperByColumn);
            const totalDoubleDaysAfter = currentDoubleDays - doubleDaysBefore + doubleDaysAfter;
            if (totalDoubleDaysAfter > maximumDoubleDays) continue;

            if (!best || range < best.range || (range === best.range && squares < best.squares)) {
              best = { firstIndex, secondIndex, firstColumn, secondColumn, duty: firstDuty, firstMinutes: firstAfter, secondMinutes: secondAfter, range, squares };
            }
          }
        }
      }
    }

    if (!best) break;
    const first = invigilators[best.firstIndex];
    const second = invigilators[best.secondIndex];
    const firstPaper = paperByColumn.get(best.firstColumn)!;
    const secondPaper = paperByColumn.get(best.secondColumn)!;
    removeAssignment(first, firstPaper, best.duty, paperByColumn);
    removeAssignment(second, secondPaper, best.duty, paperByColumn);
    addAssignment(first, secondPaper, best.duty);
    addAssignment(second, firstPaper, best.duty);
    currentMinutes = invigilators.map((inv) => inv.minutes);
    currentRange = best.range;
    currentSquares = best.squares;
  }
}

// Use actual calendar days for consecutive runs, and exam-day positions for
// gaps so a school holiday does not look like an unfair break.
function examDayNumber(date: string) {
  if (/^\d{5}(?:\.0+)?$/.test(date)) return Number(date);
  const local = parseDate(date);
  const ms = local
    ? Date.UTC(local.getFullYear(), local.getMonth(), local.getDate())
    : Date.parse(date);
  return Math.floor(ms / 86400000) + 25569;
}

function spreadDutyDates(invigilators: Invigilator[], paperByColumn: Map<number, Paper>) {
  const days = new Map<number, number>();
  for (const paper of paperByColumn.values()) {
    if (paper.required.I + paper.required.AA + paper.required.S > 0) {
      days.set(paper.column, examDayNumber(paper.date));
    }
  }
  const dates = [...new Set(days.values())].sort((a, b) => a - b);
  if (dates.length < 3 || dates.some(day => !Number.isFinite(day))) return;
  const rank = new Map(dates.map((day, i) => [day, i]));

  function measure(columns: number[]) {
    const unique = [...new Set(columns.map(c => days.get(c)!))].sort((a, b) => a - b);
    const doubles = columns.length - unique.length;
    let run = 0, longest = 0, penalty = 0;
    for (let i = 0; i < unique.length; i++) {
      run = i && unique[i] === unique[i - 1] + 1 ? run + 1 : 1;
      longest = Math.max(longest, run);
      penalty += 6 * (run - 1) ** 2;
      if (i) penalty += (rank.get(unique[i])! - rank.get(unique[i - 1])! - 1) ** 2;
    }
    // Include the unused dates at both ends of a teacher's exam period.
    if (unique.length > 1) {
      penalty += rank.get(unique[0])! ** 2 + (dates.length - 1 - rank.get(unique[unique.length - 1])!) ** 2;
    }
    return { doubles, longest, penalty };
  }

  // Equal roles and durations keep each teacher's counts and minutes intact.
  // Bound the search and accept only improvements that do not lengthen either run.
  const rosters = invigilators.map(inv => [...inv.assignments.keys()]);
  const scores = rosters.map(measure);
  for (let pass = 0; pass < 4; pass++) {
    let improved = false;
    for (let i = 0; i < invigilators.length; i++) {
      const a = invigilators[i];
      for (let j = i + 1; j < invigilators.length; j++) {
        const b = invigilators[j];
        let bestGain = 0;
        let best: { x: number; y: number; duty: Duty } | undefined;
        for (const x of rosters[i]) {
          const px = paperByColumn.get(x)!;
          const duty = a.assignments.get(x)!;
          if (!canAssign(b, px) || teachesSubject(b, px.subject)) continue;
          for (const y of rosters[j]) {
            const py = paperByColumn.get(y)!;
            if (px.date === py.date || b.assignments.get(y) !== duty ||
                dutyMinutes(px, duty) !== dutyMinutes(py, duty) ||
                !canAssign(a, py) || teachesSubject(a, py.subject)) continue;
            const nextA = measure(rosters[i].map(c => c === x ? y : c));
            if (nextA.doubles > scores[i].doubles || nextA.longest > scores[i].longest) continue;
            const nextB = measure(rosters[j].map(c => c === y ? x : c));
            if (nextB.doubles > scores[j].doubles || nextB.longest > scores[j].longest) continue;
            const gain = scores[i].penalty + scores[j].penalty - nextA.penalty - nextB.penalty;
            if (gain > bestGain) {
              bestGain = gain;
              best = { x, y, duty };
            }
          }
        }
        if (!best) continue;
        const { x, y, duty } = best;
        const px = paperByColumn.get(x)!;
        const py = paperByColumn.get(y)!;
        removeAssignment(a, px, duty, paperByColumn);
        removeAssignment(b, py, duty, paperByColumn);
        addAssignment(a, py, duty);
        addAssignment(b, px, duty);
        for (const index of [i, j]) {
          rosters[index] = [...invigilators[index].assignments.keys()];
          scores[index] = measure(rosters[index]);
        }
        improved = true;
      }
    }
    if (!improved) break;
  }
}

function formulaTerms(terms: string[]) {
  return terms.length ? terms.join("+") : "0";
}

function setSummaryFormulas(schedule: any, papers: Paper[], firstRow: number, lastRow: number) {
  const firstColumn = papers[0].column;
  const lastColumn = papers[papers.length - 1].column;
  const firstName = columnName(firstColumn);
  const lastName = columnName(lastColumn);
  const normalTerms: string[] = [];
  const aaTerms: string[] = [];
  const amTerms: string[] = [];
  const pmTerms: string[] = [];
  const dates = [...new Set(papers.map((paper) => paper.date))];
  for (const paper of [...papers].sort((a, b) => a.column - b.column)) {
    const col = columnName(paper.column);
    normalTerms.push(`IF(${col}{r}="I",${paper.normalMinutes},0)`);
    aaTerms.push(`IF(${col}{r}="AA",${paper.aaMinutes},0)`);
    const countTerm = `COUNTIF(${col}{r},"I")+COUNTIF(${col}{r},"AA")+COUNTIF(${col}{r},"S")`;
    if (paper.session === "AM") amTerms.push(countTerm);
    if (paper.session === "PM") pmTerms.push(countTerm);
  }
  for (let row = firstRow; row <= lastRow; row++) {
    const range = `${firstName}${row}:${lastName}${row}`;
    schedule.cell(row, 4).formula(`COUNTIF(${range},"I")`);
    schedule.cell(row, 5).formula(`COUNTIF(${range},"AA")`);
    schedule.cell(row, 6).formula(`D${row}+E${row}`);
    schedule.cell(row, 7).formula(`COUNTIF(${range},"S")`);
    schedule.cell(row, 8).formula(`${formulaTerms(normalTerms).replaceAll("{r}", String(row))}+${formulaTerms(aaTerms).replaceAll("{r}", String(row))}`);
    schedule.cell(row, 9).formula(formulaTerms(amTerms).replaceAll("{r}", String(row)));
    schedule.cell(row, 10).formula(formulaTerms(pmTerms).replaceAll("{r}", String(row)));
    const doubleTerms: string[] = [];
    for (const date of dates) {
      const amRefs: string[] = [];
      const pmRefs: string[] = [];
      for (const paper of papers.filter((item) => item.date === date)) {
        const col = columnName(paper.column);
        const term = `COUNTIF(${col}${row},"I")+COUNTIF(${col}${row},"AA")+COUNTIF(${col}${row},"S")`;
        if (paper.session === "AM") amRefs.push(term);
        if (paper.session === "PM") pmRefs.push(term);
      }
      if (amRefs.length && pmRefs.length) doubleTerms.push(`IF(AND((${amRefs.join("+")})>0,(${pmRefs.join("+")})>0),1,0)`);
    }
    schedule.cell(row, 11).formula(formulaTerms(doubleTerms));
  }
}

function writeSchedule(schedule: any, papers: Paper[], invigilators: Invigilator[], shortages: Array<{ code: string; duty: Duty; required: number; assigned: number }>) {
  const lastRow = lastNamedRow(schedule);
  const shortageCodes = new Set(shortages.filter((item) => item.assigned < item.required).map((item) => item.code));
  for (const paper of papers) {
    if (shortageCodes.has(paper.code)) setFill(schedule.cell(3, paper.column), ORANGE);
    for (let row = 6; row <= lastRow; row++) {
      schedule.cell(row, paper.column).clear();
      setFill(schedule.cell(row, paper.column));
    }
  }
  for (const inv of invigilators) {
    for (const paper of papers) {
      if (inv.unavailableColumns.has(paper.unavailabilityColumn)) setText(schedule, inv.row, paper.column, "X");
    }
    for (const [column, duty] of inv.assignments.entries()) {
      const paper = papers.find((item) => item.column === column)!;
      setText(schedule, inv.row, column, duty);
      setFill(schedule.cell(inv.row, column), teachesSubject(inv, paper.subject) ? RED : YELLOW);
      schedule.cell(inv.row, column).style("horizontalAlignment", CENTER).style("verticalAlignment", CENTER);
    }
  }
  setSummaryFormulas(schedule, papers, 6, lastRow);
  const noteRow = lastRow + 2;
  // Keep notes readable under narrow columns. Split long lists before
  // reaching Excel's maximum row height, leaving the legend below them.
  const notes = shortages.map(item => `${item.code} ${item.duty}: required ${item.required}, assigned ${item.assigned}`);
  if (!notes.length) notes.push("All grouped duty requirements filled.");
  setText(schedule, noteRow, 1, "Scheduling notes");
  let nextRow = noteRow;
  for (let i = 0; i < notes.length; i += 16) {
    const batch = notes.slice(i, i + 16);
    schedule.row(nextRow).height(SCHEDULE_LINE * Math.max(2, Math.ceil(batch.length / 2) + 1));
    schedule.range(`A${nextRow}:K${nextRow}`).style("verticalAlignment", CENTER).style("wrapText", true);
    schedule.range(`B${nextRow}:K${nextRow}`).merged(true);
    setText(schedule, nextRow, 2, batch.join("; "));
    nextRow++;
  }
  writeLegend(schedule, nextRow, [
    ["", "Subject clash. The teacher teaches the subject being invigilated.", RED],
    ["", "Staffing shortfall. Check the paper code in Scheduling notes.", ORANGE],
    ["", "Assigned duty", YELLOW],
    ["I", "Normal invigilation"],
    ["AA", "Access arrangements or prompter duty"],
    ["S", "Standby duty"],
    ["X", "Teacher unavailable"]
  ]);
}

export async function createDutyScheduleSheet(unavailabilityBuffer: Buffer) {
  const workbook = await XlsxPopulate.fromDataAsync(unavailabilityBuffer);
  const examDates = workbook.sheet("Exam Dates");
  const unavailability = workbook.sheet("Unavailability");
  if (!examDates || !unavailability) throw new Error("Workbook must contain Exam Dates and Unavailability sheets.");
  // The availability grid is a snapshot. Editing a flagged date or code in
  // Exam Dates alone would leave its old session and blocked dates in place.
  const { firstPaper } = timetableColumns(examDates);
  if (unavailability.cell("A1").value() === CHECK_DATES || examLegendRow(examDates, firstPaper) ||
      timetableIssues(examDates).affected.size) {
    throw new Error("Check Exam Dates for missing dates or duplicate papers. " + REPEAT_STEP);
  }
  const schedule = createScheduleSheet(workbook, unavailability);
  const papers = collectPapers(examDates, schedule, unavailability);
  const invigilators = collectInvigilators(schedule, unavailability);
  if (papers.length === 0) throw new Error("No schedule columns found.");
  if (invigilators.length === 0) throw new Error("No invigilators found.");
  const paperByColumn = new Map(papers.map((paper) => [paper.column, paper]));
  let targetMinutes = papers.reduce((sum, paper) => sum + paper.required.I * paper.normalMinutes + paper.required.AA * paper.aaMinutes, 0) / invigilators.length;
  const shortages = makeSchedule(papers, invigilators, targetMinutes);
  targetMinutes = invigilators.reduce((sum, inv) => sum + inv.minutes, 0) / invigilators.length;
  improveByTransfer(invigilators, paperByColumn, targetMinutes);
  rebalanceStandby(invigilators, papers, paperByColumn);
  improveStandbyDoubleDays(invigilators, paperByColumn);
  improveMinutesBySwap(invigilators, paperByColumn, targetMinutes);
  spreadDutyDates(invigilators, paperByColumn);
  writeSchedule(schedule, papers, invigilators, shortages);
  return outputWorkbook(workbook);
}
