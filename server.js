const express = require("express");
const multer = require("multer");
const XLSX = require("xlsx");
const archiver = require("archiver");
const path = require("path");
const { Readable } = require("stream");

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.static(path.join(__dirname, "public")));

// ── Helpers ────────────────────────────────────────────────────────────────
const round2 = n => Math.round((parseFloat(n) || 0) * 100) / 100;
const fmt$ = n => {
  const v = parseFloat(n) || 0;
  return (v < 0 ? "-$" : "$") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};

// ── Parse raw State XLS ────────────────────────────────────────────────────
function parseStateRaw(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

  const STATE_RE = /^[A-Z]{2}$/;
  const results = {}; // { STATE: { ntsa, discount, freight, sp, div } }
  let reportDate = null;
  let currentDiv = "";

  for (const row of rows) {
    const c0 = String(row[0] || "").trim();
    const c2 = String(row[2] || "").trim();

    // Grab date from any date cell
    if (!reportDate) {
      for (const cell of row) {
        if (cell instanceof Date) { reportDate = cell; break; }
        if (typeof cell === "string" && /\d{4}-\d{2}-\d{2}/.test(cell)) {
          reportDate = new Date(cell); break;
        }
      }
    }

    if (c0 === "Division:") { currentDiv = String(row[1] || "").trim(); continue; }

    // Invoice row: col2 = IN or CM, col4 = date
    if ((c2 === "IN" || c2 === "CM") && row[4]) {
      const state = c0;
      const sp = String(row[6] || "").trim();
      const ntsa = round2(row[7]);
      const discount = round2(row[8]);
      const freight = round2(row[9]);

      if (STATE_RE.test(state)) {
        if (!results[state]) results[state] = { ntsa: 0, discount: 0, freight: 0, sp: "", div: currentDiv };
        results[state].ntsa = round2(results[state].ntsa + ntsa);
        results[state].discount = round2(results[state].discount + discount);
        results[state].freight = round2(results[state].freight + freight);
        if (!results[state].sp && sp && sp !== "0000") results[state].sp = sp;
      }
    }
  }

  return { stateData: results, reportDate: reportDate || new Date() };
}

// ── Parse raw Salesperson XLS ──────────────────────────────────────────────
// Reads SP subtotal rows directly (col1 === 0, col0 = SP name, col2 = NTSA)
function parseSalespersonRaw(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

  const results = {}; // { "SP_DIV": { sp, ntsa, discount, freight, div } }
  let currentDiv = "01";

  for (const row of rows) {
    const c0 = String(row[0] || "").trim();
    const c1 = row[1];
    const c2 = row[2];

    // Division header: "01", "03", "07"
    if (/^\d{2}$/.test(c0) && (c1 === "" || c1 == null || isNaN(c1))) {
      currentDiv = c0; continue;
    }

    // SP subtotal row: col0 = SP name (letters), col1 = 0 (numeric), col2 = NTSA total
    // col3 = discount, col4 = freight
    // Target report value = NTSA - Discount (confirmed by comparing report to raw data)
    if (
      /^[A-Z]{2,5}$/.test(c0) &&
      c0 !== "IN" && c0 !== "CM" &&
      (c1 === 0 || c1 === "0") &&
      c2 !== "" && c2 != null && !isNaN(parseFloat(c2))
    ) {
      const key = `${c0}_${currentDiv}`;
      const ntsa = round2(c2);
      const discount = round2(row[3]);
      const freight = round2(row[4]);
      results[key] = {
        sp: c0,
        ntsa: round2(ntsa - discount), // target report value = NTSA minus Discount
        rawNtsa: ntsa,
        discount,
        freight,
        div: currentDiv
      };
    }
  }

  return results;
}

// ── Update State Report ────────────────────────────────────────────────────
function updateStateReport(buffer, stateData, reportDate) {
  const wb = XLSX.read(buffer, { type: "buffer" });
  const day = reportDate.getDate();
  const month = reportDate.toLocaleString("en-US", { month: "long" });
  const year = reportDate.getFullYear();
  const mm = String(reportDate.getMonth() + 1).padStart(2, "0");
  const yy = String(year).slice(-2);

  // ── Sheet 1: Monthly cumulative ──────────────────────────────────────────
  const ws1 = wb.Sheets[wb.SheetNames[0]];
  const rows1 = XLSX.utils.sheet_to_json(ws1, { header: 1, defval: "" });

  // Update title
  rows1[0][0] = `Sales by State  ${month} ${year}`;

  // Find header row index
  let hdr1 = 1;
  for (let i = 0; i < rows1.length; i++) {
    if (String(rows1[i][1] || "").trim() === "State") { hdr1 = i; break; }
  }

  // Update state rows
  for (let i = hdr1 + 1; i < rows1.length - 1; i++) {
    const row = rows1[i];
    const state = String(row[1] || "").trim();
    if (!state || state === "others" || state === "State") continue;

    const d = stateData[state];
    const addNTSA = d ? d.ntsa : 0;
    const addDiscount = d ? d.discount : 0;
    const addFreight = d ? d.freight : 0;
    const addNetSales = round2(addNTSA + addDiscount);
    const addTotal = round2(addNetSales + addFreight);

    row[2] = round2((parseFloat(row[2]) || 0) + addNTSA);       // Sales-Discount
    row[3] = round2((parseFloat(row[3]) || 0) + addNetSales);   // Net Sales
    row[4] = round2((parseFloat(row[4]) || 0) + addDiscount);   // Discount
    row[5] = round2((parseFloat(row[5]) || 0) + addFreight);    // Freight
    row[6] = round2((parseFloat(row[6]) || 0) + addTotal);      // Total Sales
    row[8] = row[2];                                             // 누계 = Sales-Discount

    if (d && d.sp) row[10] = d.sp;

    const target = parseFloat(row[7]) || 0;
    row[9] = target > 0 ? round2(row[8] / target * 1e6) / 1e6 : 0;
  }

  // Grand total row
  const last1 = rows1[rows1.length - 1];
  if (last1) {
    let t2=0, t3=0, t4=0, t5=0, t6=0;
    for (let i = hdr1+1; i < rows1.length-1; i++) {
      t2 += parseFloat(rows1[i][2]) || 0;
      t3 += parseFloat(rows1[i][3]) || 0;
      t4 += parseFloat(rows1[i][4]) || 0;
      t5 += parseFloat(rows1[i][5]) || 0;
      t6 += parseFloat(rows1[i][6]) || 0;
    }
    last1[2] = round2(t2); last1[3] = round2(t3); last1[4] = round2(t4);
    last1[5] = round2(t5); last1[6] = round2(t6); last1[8] = round2(t2);
    const tgt = parseFloat(last1[7]) || 0;
    last1[9] = tgt > 0 ? round2(t2 / tgt * 1e6) / 1e6 : 0;
  }

  wb.Sheets[wb.SheetNames[0]] = XLSX.utils.aoa_to_sheet(rows1);

  // ── Sheet 2: Daily ───────────────────────────────────────────────────────
  const ws2 = wb.Sheets[wb.SheetNames[1]];
  const rows2 = XLSX.utils.sheet_to_json(ws2, { header: 1, defval: "" });

  rows2[0][0] = `Sales by State ${day}/${mm}/${yy}`;

  let hdr2 = 1;
  for (let i = 0; i < rows2.length; i++) {
    if (String(rows2[i][1] || "").trim() === "State") { hdr2 = i; break; }
  }

  for (let i = hdr2+1; i < rows2.length-1; i++) {
    const row = rows2[i];
    const state = String(row[1] || "").trim();
    if (!state || state === "others" || state === "State") continue;

    const d = stateData[state];
    if (d && d.ntsa !== 0) {
      row[2] = d.ntsa;
      row[3] = round2(d.ntsa + d.discount);
      row[4] = d.discount;
      row[5] = d.freight;
      row[6] = round2(d.ntsa + d.discount + d.freight);
    } else {
      row[2] = 0; row[3] = ""; row[4] = ""; row[5] = ""; row[6] = 0;
    }
  }

  // Daily grand total
  const last2 = rows2[rows2.length - 1];
  if (last2) {
    let t2=0, t3=0, t4=0, t5=0, t6=0;
    for (let i = hdr2+1; i < rows2.length-1; i++) {
      t2 += parseFloat(rows2[i][2]) || 0;
      t3 += parseFloat(rows2[i][3]) || 0;
      t4 += parseFloat(rows2[i][4]) || 0;
      t5 += parseFloat(rows2[i][5]) || 0;
      t6 += parseFloat(rows2[i][6]) || 0;
    }
    last2[2]=round2(t2); last2[3]=round2(t3); last2[4]=round2(t4);
    last2[5]=round2(t5); last2[6]=round2(t6);
  }

  wb.Sheets[wb.SheetNames[1]] = XLSX.utils.aoa_to_sheet(rows2);

  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

// ── Update Salesperson Report ──────────────────────────────────────────────
// Row map (0-indexed): HOUSE=2, TMC=5, KSJ(01)=8, DML=11, JWK=14
//                      HW(DIV03)=20, JMS(DIV06)=21, SA=22, KSJ(DIV07)=23
//                      DIV01 TOTAL=17, DIV07 TOTAL=24, GRAND TOTAL=28
// Col map: row1 has day numbers starting at col1. MTD=col24, MTD TOTAL=col25, TARGET=col26, %=col27
function updateSalespersonReport(buffer, spData, reportDate) {
  const wb = XLSX.read(buffer, { type: "buffer" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

  const day = reportDate.getDate();

  // Find which column corresponds to this day in row 1
  const hdrRow = rows[1] || [];
  let dayColIdx = -1;
  for (let j = 0; j < hdrRow.length; j++) {
    if (parseFloat(hdrRow[j]) === day) { dayColIdx = j; break; }
  }

  // If not found, find the next empty slot after the last filled day column
  if (dayColIdx === -1) {
    // Find last column with a day number (numeric, between 1-31)
    let lastDayCol = 0;
    for (let j = 1; j < 24; j++) { // day cols are between col1 and col22
      const v = parseFloat(hdrRow[j]);
      if (!isNaN(v) && v >= 1 && v <= 31) lastDayCol = j;
    }
    dayColIdx = lastDayCol + 1;
    rows[1][dayColIdx] = day;
  }

  // Build SP lookup from spData
  // spData keys: "TMC_01", "DML_01", "KSJ_01", "JWK_01", "0000_01", "HW_03", "KSJ_07"
  const get = (sp, div) => {
    const key = `${sp}_${div}`;
    return spData[key] ? spData[key].ntsa : 0;
  };

  // Find each SP's row index by col0 value, also track which division for KSJ
  // We'll match rows by their col0 label exactly
  let ksjDiv01Row = -1, ksjDiv07Row = -1;

  for (let i = 2; i < rows.length; i++) {
    const c0 = String(rows[i][0] || "").trim();
    const c23 = String(rows[i][23] || "").trim(); // mirror SP col

    // Determine which KSJ row this is by context (div01 KSJ comes before div07 KSJ)
    if (c0 === "KSJ" && c23 === "KSJ") {
      if (ksjDiv01Row === -1) ksjDiv01Row = i;
      else ksjDiv07Row = i;
    }

    let val = null;

    if (c0 === "HOUSE")        val = get("0000", "01");
    else if (c0 === "TMC")     val = get("TMC", "01");
    else if (c0 === "KSJ" && i === ksjDiv01Row) val = get("KSJ", "01");
    else if (c0 === "DML")     val = get("DML", "01");
    else if (c0 === "JWK")     val = get("JWK", "01");
    else if (c0 === "HW(DIV03)" || c0 === "HW") val = get("HW", "03");
    else if (c0 === "JMS(DIV06)" || c0 === "JMS") val = 0; // not in raw today
    else if (c0 === "SA")      val = 0;
    else if (c0 === "KSJ" && i === ksjDiv07Row) val = get("KSJ", "07");

    // Division totals — sum the already-net values
    else if (c0 === "DIV01 TOTAL") {
      val = round2(get("0000","01") + get("TMC","01") + get("KSJ","01") + get("DML","01") + get("JWK","01"));
    }
    else if (c0 === "DIV07 TOTAL") {
      val = get("KSJ","07");
    }
    else if (c0 === "GRAND TOAL" || c0 === "GRAND TOTAL") {
      val = round2(Object.values(spData).reduce((s,v) => s + v.ntsa, 0));
    }

    if (val !== null) {
      rows[i][dayColIdx] = val;
    }
  }

  // Recalculate MTD (col 24 = "MONTH TO DATE TOTAL") for main SP rows
  // MTD TOTAL = sum of all day columns (col1 through last filled day col)
  const mtdTotalCol = 25; // "MONTH TO DATE TOTAL"
  const targetCol   = 26; // "MONTH TARGET"
  const pctCol      = 27; // "%"

  const SP_SALES_ROWS = ["HOUSE","TMC","KSJ","DML","JWK","HW(DIV03)","HW","JMS(DIV06)","JMS","SA","EX","CUSTOM","DIV01 TOTAL","DIV07 TOTAL"];

  for (let i = 2; i < rows.length; i++) {
    const c0 = String(rows[i][0] || "").trim();
    if (!SP_SALES_ROWS.includes(c0) && c0 !== "GRAND TOAL" && c0 !== "GRAND TOTAL") continue;

    // Sum all day columns (cols 1 through dayColIdx)
    let mtd = 0;
    for (let j = 1; j <= dayColIdx; j++) {
      const v = parseFloat(rows[i][j]);
      if (!isNaN(v)) mtd += v;
    }
    rows[i][mtdTotalCol] = round2(mtd);

    // Update %
    const tgt = parseFloat(rows[i][targetCol]) || 0;
    if (tgt > 0) rows[i][pctCol] = round2(mtd / tgt * 1e6) / 1e6;
  }

  wb.Sheets[wb.SheetNames[0]] = XLSX.utils.aoa_to_sheet(rows);
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

// ── Process endpoint ───────────────────────────────────────────────────────
app.post("/api/process", upload.fields([
  { name: "rawState",   maxCount: 1 },
  { name: "rawSP",      maxCount: 1 },
  { name: "reportState", maxCount: 1 },
  { name: "reportSP",   maxCount: 1 }
]), async (req, res) => {
  try {
    const rawStateBuf   = req.files["rawState"]?.[0]?.buffer;
    const rawSPBuf      = req.files["rawSP"]?.[0]?.buffer;
    const reportStateBuf = req.files["reportState"]?.[0]?.buffer;
    const reportSPBuf   = req.files["reportSP"]?.[0]?.buffer;

    if (!rawStateBuf || !rawSPBuf || !reportStateBuf || !reportSPBuf) {
      return res.status(400).json({ error: "Please upload all 4 files." });
    }

    // Parse raw data
    const { stateData, reportDate } = parseStateRaw(rawStateBuf);
    const spData = parseSalespersonRaw(rawSPBuf);

    // Update reports
    const updatedStateBuf = updateStateReport(reportStateBuf, stateData, reportDate);
    const updatedSPBuf    = updateSalespersonReport(reportSPBuf, spData, reportDate);

    const dateStr = reportDate.toLocaleDateString("en-US", { month: "2-digit", day: "2-digit", year: "numeric" }).replace(/\//g, "-");
    const stateFilename = `report_-_sales_by_state_${dateStr}.xlsx`;
    const spFilename    = `report_-_TARGET_REPORT_BY_salesperson_${dateStr}.xlsx`;

    // Build summary for UI
    const stateEntries = Object.entries(stateData).sort((a,b) => b[1].ntsa - a[1].ntsa);
    const spEntries    = Object.entries(spData).sort((a,b) => b[1].ntsa - a[1].ntsa);
    const totalNTSA    = stateEntries.reduce((s,[,v]) => s + v.ntsa, 0);
    const totalFreight = stateEntries.reduce((s,[,v]) => s + v.freight, 0);

    const summary = {
      date: reportDate.toLocaleDateString("en-US"),
      totalNTSA: fmt$(totalNTSA),
      totalFreight: fmt$(totalFreight),
      statesActive: stateEntries.filter(([,v]) => v.ntsa !== 0).length,
      stateRows: stateEntries.map(([state, v]) => ({
        state, sp: v.sp,
        ntsa: fmt$(v.ntsa), discount: fmt$(v.discount),
        freight: fmt$(v.freight),
        total: fmt$(round2(v.ntsa + v.discount + v.freight))
      })),
      spRows: spEntries.map(([key, v]) => ({
        sp: v.sp, div: v.div,
        ntsa: fmt$(v.ntsa), discount: fmt$(v.discount), freight: fmt$(v.freight)
      }))
    };

    // Send as zip
    res.setHeader("Content-Type", "application/zip");
    res.setHeader("Content-Disposition", `attachment; filename="Alicia_Reports_${dateStr}.zip"`);

    const archive = archiver("zip");
    archive.pipe(res);
    archive.append(Buffer.from(updatedStateBuf), { name: stateFilename });
    archive.append(Buffer.from(updatedSPBuf),    { name: spFilename });
    archive.append(Buffer.from(JSON.stringify(summary, null, 2)), { name: "summary.json" });
    await archive.finalize();

  } catch (e) {
    console.error(e);
    if (!res.headersSent) res.status(500).json({ error: e.message });
  }
});

// Preview endpoint — returns summary JSON without downloading files
app.post("/api/preview", upload.fields([
  { name: "rawState", maxCount: 1 },
  { name: "rawSP",    maxCount: 1 }
]), (req, res) => {
  try {
    const rawStateBuf = req.files["rawState"]?.[0]?.buffer;
    const rawSPBuf    = req.files["rawSP"]?.[0]?.buffer;
    if (!rawStateBuf || !rawSPBuf) return res.status(400).json({ error: "Upload both raw files." });

    const { stateData, reportDate } = parseStateRaw(rawStateBuf);
    const spData = parseSalespersonRaw(rawSPBuf);

    const stateEntries = Object.entries(stateData).sort((a,b) => b[1].ntsa - a[1].ntsa);
    const spEntries    = Object.entries(spData).sort((a,b) => b[1].ntsa - a[1].ntsa);
    const totalNTSA    = stateEntries.reduce((s,[,v]) => s + v.ntsa, 0);
    const totalFreight = stateEntries.reduce((s,[,v]) => s + v.freight, 0);

    res.json({
      date: reportDate.toLocaleDateString("en-US"),
      totalNTSA: fmt$(totalNTSA),
      totalFreight: fmt$(totalFreight),
      statesActive: stateEntries.filter(([,v]) => v.ntsa !== 0).length,
      stateRows: stateEntries.map(([state, v]) => ({
        state, sp: v.sp,
        ntsa: fmt$(v.ntsa), discount: fmt$(v.discount),
        freight: fmt$(v.freight),
        total: fmt$(round2(v.ntsa + v.discount + v.freight))
      })),
      spRows: spEntries.map(([key, v]) => ({
        sp: v.sp, div: v.div,
        ntsa: fmt$(v.ntsa), discount: fmt$(v.discount), freight: fmt$(v.freight)
      }))
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.listen(PORT, () => console.log(`Alicia Report Updater running on port ${PORT}`));
