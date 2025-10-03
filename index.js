import express, { Router } from "express";
import pool from "./db.js";
import multer from "multer";
import ExcelJS from "exceljs";
import cors from "cors";

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(cors({ origin: "*" }));

function mySqlDateConverted(value) {
  if (value == null || value === "") return null;

  // 1) Real JS Date
  if (value && typeof value.getFullYear === "function") {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, "0");
    const d = String(value.getDate()).padStart(2, "0");
    if (y < 1900 || y > 2100) return null;
    return `${y}-${m}-${d}`;
  }

  // 2) Excel serial numbers
  if (typeof value === "number" && isFinite(value)) {
    const jsDate = new Date(Math.round((value - 25569) * 86400 * 1000));
    if (!isNaN(jsDate.getTime())) {
      const y = jsDate.getFullYear();
      const m = String(jsDate.getMonth() + 1).padStart(2, "0");
      const d = String(jsDate.getDate()).padStart(2, "0");
      if (y < 1900 || y > 2100) return null;
      return `${y}-${m}-${d}`;
    }
  }

  // 3) Excel objects -> text
  if (typeof value === "object") {
    if (value.result !== undefined) value = value.result;
    else if (value.text) value = value.text;
    else if (Array.isArray(value.richText))
      value = value.richText.map((t) => t.text || "").join("");
    else value = String(value);
  }

  // 4) Strings like 1.4.2025, 01/04/2025, 2025-04-01
  const parts = String(value)
    .trim()
    .split(/[^0-9]+/)
    .filter(Boolean);
  if (parts.length !== 3) return null;

  let [a, b, c] = parts;
  let day, month, year;

  if (a.length === 4) {
    // yyyy-mm-dd
    year = a;
    month = b;
    day = c;
  } else if (c.length === 4) {
    // dd-mm-yyyy
    day = a;
    month = b;
    year = c;
  } else {
    // dd-mm-yy
    day = a;
    month = b;
    year = c;
  }

  if (year.length === 2) {
    const yy = Number(year);
    year = (yy > 69 ? "19" : "20") + year; // 00-69 => 2000s, 70-99 => 1900s
  }

  const yNum = Number(year),
    mNum = Number(month),
    dNum = Number(day);
  if (
    !Number.isFinite(yNum) ||
    !Number.isFinite(mNum) ||
    !Number.isFinite(dNum)
  )
    return null;

  // If month out of range but day <= 12, swap (handles accidental mm/dd)
  if ((mNum < 1 || mNum > 12) && dNum >= 1 && dNum <= 12) {
    const tmp = month;
    month = day;
    day = tmp;
  }

  // Validate after swap
  const mOk = Number(month) >= 1 && Number(month) <= 12;
  const dOk = Number(day) >= 1 && Number(day) <= 31;
  const yOk = yNum >= 1900 && yNum <= 2100;
  if (!mOk || !dOk || !yOk) return null;

  return `${String(yNum).padStart(4, "0")}-${String(Number(month)).padStart(
    2,
    "0"
  )}-${String(Number(day)).padStart(2, "0")}`;
}

app.post(
  "/api/c-grade-rework/upload",
  upload.single("file"),
  async (req, res) => {
    if (!req.file)
      return res.status(400).json({ error: "Please upload file!" });

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(req.file.buffer);
      const sheet = workbook.worksheets[0];
      if (!sheet) return res.status(400).json({ error: "No sheet found" });

      const rowsToInsert = [];
      const datesSet = new Set();

      const num = (v) =>
        v === null || v === undefined || v === "" ? null : Number(v) || 0;
      const text = (v) =>
        v === null || v === undefined ? null : String(v).trim();

      sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return; // skip header row

        // 👇 adapt column indexes according to your c-grade Excel file
        const production_date = mySqlDateConverted(row.getCell(1).value);
        if (!production_date) return;

        const size = text(row.getCell(2).value);
        const thickness = text(row.getCell(3).value);
        const brand = text(row.getCell(4).value);
        const layer = num(row.getCell(5).value);
        const marking = text(row.getCell(6).value);
        const fa = num(row.getCell(7).value);
        const na = num(row.getCell(8).value);
        const reason = text(row.getCell(9).value);
        const wf = text(row.getCell(10).value);
        const month = text(row.getCell(11).value);

        rowsToInsert.push([
          production_date,
          size,
          thickness,
          brand,
          layer,
          marking,
          fa,
          na,
          reason,
          wf,
          month,
        ]);

        datesSet.add(production_date);
      });

      if (rowsToInsert.length === 0) {
        return res.status(400).json({ error: "No valid rows found to insert" });
      }

      const conn = await pool.getConnection();
      const dates = [...datesSet];

      try {
        await conn.beginTransaction();

        if (dates.length) {
          await conn.query(
            `DELETE FROM c_grade_rework WHERE event_date IN (?)`,
            [dates]
          );
        }

        const insertSql = `
        INSERT INTO c_grade_rework
          (event_date, size_val, thickness, brand,
        layer, marking, fa,na,
        reason,wf, month_label)
        VALUES ?
      `;

        const chunkSize = 500;
        for (let i = 0; i < rowsToInsert.length; i += chunkSize) {
          const chunk = rowsToInsert.slice(i, i + chunkSize);
          await conn.query(insertSql, [chunk]);
        }

        await conn.commit();
        res.json({
          success: true,
          insertedRows: rowsToInsert.length,
          datesReplaced: dates,
        });
      } catch (dbErr) {
        await conn.rollback().catch(() => {});
        console.error("DB error:", dbErr);
        res.status(500).json({ error: "DB error", details: dbErr.message });
      } finally {
        conn.release();
      }
    } catch (err) {
      console.error("Upload/parsing error:", err);
      res.status(500).json({ error: "Server error", details: err.message });
    }
  }
);
//<==== plywood-production upload api ====>//
app.post(
  "/api/plywood-production/upload",
  upload.single("file"),
  async (req, res) => {
    if (!req.file)
      return res.status(400).json({ error: "Please upload file!" });

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(req.file.buffer);
      const sheet = workbook.worksheets[0];
      if (!sheet) return res.status(400).json({ error: "No sheet found" });

      const rowsToInsert = [];
      const datesSet = new Set();

      // Helper to coerce numeric-ish cells cleanly
      const num = (v) =>
        v === null || v === undefined || v === "" ? null : Number(v) || 0;
      const text = (v) =>
        v === null || v === undefined ? null : String(v).trim();

      sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return; // header row

        const production_date = mySqlDateConverted(row.getCell(1).value);
        if (!production_date) return; // skip invalid date rows

        const month_label = text(row.getCell(2).value);
        const hp_no = text(row.getCell(3).value);
        const shift = text(row.getCell(4).value);
        const incharge = text(row.getCell(5).value);
        const length = num(row.getCell(6).value);
        const width = num(row.getCell(7).value);
        const thickness = num(row.getCell(8).value);
        const prod_pcs = num(row.getCell(9).value);
        const product = text(row.getCell(10).value);
        const size = text(row.getCell(11).value);
        const sqm = num(row.getCell(12).value);
        const na = num(row.getCell(13).value);
        const glue_line = text(row.getCell(14).value);
        const cbm = num(row.getCell(15).value);
        const feet = num(row.getCell(16).value);
        const grade = text(row.getCell(17).value);
        const despatch = text(row.getCell(18).value);
        const w_day = text(row.getCell(19).value);
        const hp_run = text(row.getCell(20).value);
        const prod_na = num(row.getCell(21).value);
        const act_product = text(row.getCell(22).value);
        const for_glueline = text(row.getCell(23).value);

        rowsToInsert.push([
          production_date,
          month_label,
          hp_no,
          shift,
          incharge,
          length,
          width,
          thickness,
          prod_pcs,
          product,
          size,
          sqm,
          na,
          glue_line,
          cbm,
          feet,
          grade,
          despatch,
          w_day,
          hp_run,
          prod_na,
          act_product,
          for_glueline,
        ]);

        datesSet.add(production_date);
      });

      if (rowsToInsert.length === 0) {
        return res.status(400).json({ error: "No valid rows found to insert" });
      }

      const conn = await pool.getConnection();
      const dates = [...datesSet];

      try {
        await conn.beginTransaction();

        // Remove existing data for those dates
        if (dates.length) {
          await conn.query(
            `DELETE FROM plywood_production WHERE production_date IN (?)`,
            [dates]
          );
        }

        // Chunked insert
        const insertSql = `
        INSERT INTO plywood_production
          (production_date, month, hp_number, shift, incharge,
           length, width, thickness, prod_pcs, product_type,
           size, sqm, na, glue_line, cbm, feet_measurement,
           grade, despatch, working_day, hp_run, prod_na, actual_product, glueline_category)
        VALUES ?
      `;
        const chunkSize = 500;
        for (let i = 0; i < rowsToInsert.length; i += chunkSize) {
          const chunk = rowsToInsert.slice(i, i + chunkSize);
          await conn.query(insertSql, [chunk]);
        }

        await conn.commit();
        res.json({
          success: true,
          insertedRows: rowsToInsert.length,
          datesReplaced: dates,
        });
      } catch (dbErr) {
        await conn.rollback().catch(() => {});
        console.error("DB error:", dbErr);
        res.status(500).json({ error: "DB error", details: dbErr.message });
      } finally {
        conn.release();
      }
    } catch (err) {
      console.error("Upload/parsing error:", err);
      res.status(500).json({ error: "Server error", details: err.message });
    }
  }
);
//<==== plywood-cgrade upload api =====>//
app.post(
  "/api/plywood-cgrade/upload",
  upload.single("file"),
  async (req, res) => {
    if (!req.file)
      return res.status(400).json({ error: "Please upload file!" });

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(req.file.buffer);
      const sheet = workbook.worksheets[0];
      if (!sheet) return res.status(400).json({ error: "No sheet found" });

      const rowsToInsert = [];
      const datesSet = new Set();

      sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return; // skip header row

        const eventDate = mySqlDateConverted(row.getCell(1).value);
        if (!eventDate) return;

        const month_label = row.getCell(2).value ?? null;
        const length = row.getCell(3).value ?? null;
        const width = row.getCell(4).value ?? null;
        const thickness = row.getCell(5).value ?? null;
        const pcs = row.getCell(6).value ?? null;
        const grade = row.getCell(7).value ?? null;
        const na = row.getCell(8).value ?? null;
        const size = row.getCell(9).value ?? null;
        const fa = row.getCell(10).value ?? null;

        rowsToInsert.push([
          eventDate,
          month_label,
          length,
          width,
          thickness,
          pcs,
          grade,
          na,
          size,
          fa,
        ]);
        datesSet.add(eventDate);
      });

      if (rowsToInsert.length === 0) {
        return res.status(400).json({ error: "No valid rows found to insert" });
      }

      const conn = await pool.getConnection();
      const datesArray = [...datesSet];
      try {
        await conn.beginTransaction();

        // Delete old data for these dates
        if (datesArray.length > 0) {
          console.log("Deleting rows for event_date(s):", datesArray);
          const deleteSql = `DELETE FROM plywood_c_grade_report WHERE event_date IN (?)`;
          await conn.query(deleteSql, [datesArray]);
        }

        // Insert in chunks
        const insertSql = `
        INSERT INTO plywood_c_grade_report
          (event_date, month_label, length, width, thickness, pcs, grade, na, size, fa)
        VALUES ?
      `;
        const chunkSize = 500;
        console.log(`Total rows to insert: ${rowsToInsert.length}`);
        for (let i = 0; i < rowsToInsert.length; i += chunkSize) {
          const chunk = rowsToInsert.slice(i, i + chunkSize);
          console.log(`Inserting rows ${i + 1} to ${i + chunk.length}`);
          await conn.query(insertSql, [chunk]);
        }

        await conn.commit();
        res.json({
          success: true,
          insertedRows: rowsToInsert.length,
          replacedDates: datesArray,
        });
      } catch (dbErr) {
        await conn.rollback();
        console.error("DB transaction error:", dbErr);
        res.status(500).json({ error: "DB error", details: dbErr.message });
      } finally {
        conn.release();
      }
    } catch (err) {
      console.error("Upload/parsing error:", err);
      res.status(500).json({ error: "Server error", details: err.message });
    }
  }
);
//<====cpil-67 upload api====>//
app.post("/api/cpil-67/upload", upload.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "Please upload file!" });

  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);
    const sheet = workbook.worksheets[0];
    if (!sheet) return res.status(400).json({ error: "No sheet found" });

    const rowsToInsert = [];
    const dateSet = new Set();

    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return; // skip header

      const rawDate = row.getCell(1).value;
      const production_date = mySqlDateConverted(rawDate);
      if (!production_date) return; // skip invalid dates

      const month = row.getCell(2).value ?? null;
      const length = row.getCell(3).value ?? null;
      const width = row.getCell(4).value ?? null;
      const thick = row.getCell(5).value ?? null;
      const shorting_pcs = row.getCell(6).value ?? null;
      const major = row.getCell(7).value ?? null;
      const rf = row.getCell(8).value ?? null;
      const gap = row.getCell(9).value ?? null;
      const overlap = row.getCell(10).value ?? null;
      const sand_cut = row.getCell(11).value ?? null;
      const half_inchi = row.getCell(12).value ?? null;
      const resize = row.getCell(13).value ?? null;
      const c_grade = row.getCell(14).value ?? null;
      const stamp = row.getCell(15).value ?? null;
      const grade = row.getCell(16).value ?? null;
      const type = row.getCell(17).value ?? null;
      const size = row.getCell(18).value ?? null;
      const shorting_na = row.getCell(19).value ?? null;
      const c_grade_na = row.getCell(20).value ?? null;
      const rf_na = row.getCell(21).value ?? null;
      const grading = row.getCell(22).value ?? null;
      const no_1 = row.getCell(23).value ?? null;
      const shift = row.getCell(24).value ?? null;
      const section = row.getCell(25).value ?? null;
      const nos_1 = row.getCell(26).value ?? null;
      const cg_na = row.getCell(27).value ?? null;
      const rp_na = row.getCell(28).value ?? null;
      const half_inchi_na = row.getCell(29).value ?? null;

      rowsToInsert.push([
        production_date, // date
        month, // month
        length, // length_m
        width, // width_m
        thick, // thick
        shorting_pcs, // sorting_pcs
        major, // major
        rf, // rf
        gap, // gap
        overlap, // overlap
        sand_cut, // sand_cut
        half_inchi, // half_inch
        resize, // resize
        c_grade, // c_grade
        stamp, // stamps
        grade, // grade
        type, // type
        size, // size_m
        shorting_na, // shorting_na
        c_grade_na, // cgrade_na
        rf_na, // rf_na
        grading, // grading
        no_1, // 1no
        shift, // sift   <-- check if DB really meant "shift" or typo "sift"
        section, // section
        nos_1, // 1nos
        cg_na, // cg_na
        rp_na, // rp_na
        half_inchi_na, // 1/2 NA
      ]);

      dateSet.add(production_date);
    });

    if (rowsToInsert.length === 0) {
      return res.status(400).json({ error: "No valid rows found to insert" });
    }

    const datesArray = [...dateSet];
    const conn = await pool.getConnection();

    try {
      await conn.beginTransaction();

      // 1) Delete old rows for these dates
      if (datesArray.length > 0) {
        console.log("Deleting rows for dates:", datesArray);
        const deleteSql = `DELETE FROM cpil_67 WHERE date IN (?)`;
        await conn.query(deleteSql, [datesArray]);
      }

      // 2) Insert new rows in chunks
      const insertSql = `
  INSERT INTO cpil_67
    (\`date\`, \`month\`, \`length_m\`, \`width_m\`, \`thick\`, \`sorting_pcs\`, \`major\`, \`rf\`, \`gap\`, \`overlap\`,
     \`sand_cut\`, \`half_inch\`, \`resize\`, \`c_grade\`, \`stamps\`, \`grade\`, \`type\`, \`size_m\`, \`shorting_na\`, 
     \`cgrade_na\`, \`rf_na\`, \`grading\`, \`1no\`, \`sift\`, \`section\`, \`1nos\`, \`cg_na\`, \`rp_na\`, \`1/2 NA\`)
  VALUES ?;
`;

      const chunkSize = 500;
      console.log(`Total rows to insert: ${rowsToInsert.length}`);

      for (let i = 0; i < rowsToInsert.length; i += chunkSize) {
        const chunk = rowsToInsert.slice(i, i + chunkSize);
        console.log(`Inserting rows ${i + 1} to ${i + chunk.length}`);
        await conn.query(insertSql, [chunk]);
      }

      await conn.commit();
      console.log("Transaction committed successfully");

      res.json({
        success: true,
        insertedRows: rowsToInsert.length,
        datesReplaced: datesArray,
      });
    } catch (dbErr) {
      console.error("DB transaction error:", dbErr);
      await conn.rollback().catch(() => {});
      res.status(500).json({ error: "DB error", details: dbErr.message });
    } finally {
      conn.release();
    }
  } catch (err) {
    console.error("Upload/parsing error:", err);
    res.status(500).json({ error: "Server error", details: err.message });
  }
});
//<====glue-data upload api=====>//
app.post("/api/glue-data/upload", upload.single("file"), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });

  const cleanupFile = async (fp) => {
    try {
      if (fp && fs.existsSync(fp)) await fs.promises.unlink(fp);
    } catch (e) {
      /* ignore */
    }
  };

  // ---------- helpers ----------
  const parseExcelDateToMySQL = (value) => {
    if (value === null || value === undefined) return null;
    if (value instanceof Date && !isNaN(value.getTime())) {
      const y = value.getFullYear();
      const m = String(value.getMonth() + 1).padStart(2, "0");
      const d = String(value.getDate()).padStart(2, "0");
      return `${y}-${m}-${d}`;
    }
    if (typeof value === "number" && isFinite(value)) {
      // Excel epoch conversion (1900 system). Use floor to get date portion.
      const epoch = new Date(Date.UTC(1899, 11, 30));
      const d = new Date(epoch.getTime() + Math.floor(value) * 86400000);
      if (!isNaN(d.getTime()))
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(
          2,
          "0"
        )}-${String(d.getDate()).padStart(2, "0")}`;
    }
    const s = String(value || "").trim();
    if (!s) return null;
    const parts = s.split(/[^0-9]+/).filter(Boolean);
    if (parts.length === 3) {
      let [a, b, c] = parts;
      let year = a,
        month = b,
        day = c;
      if (a.length !== 4 && c.length === 4) {
        day = a;
        month = b;
        year = c;
      }
      if (year.length === 2) year = "20" + year;
      month = String(month).padStart(2, "0");
      day = String(day).padStart(2, "0");
      return `${String(year).padStart(4, "0")}-${month}-${day}`;
    }
    const ts = Date.parse(s);
    if (!isNaN(ts)) {
      const d = new Date(ts);
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(
        2,
        "0"
      )}-${String(d.getDate()).padStart(2, "0")}`;
    }
    return null;
  };

  const parseExcelTimeToMySQL = (value) => {
    if (value === null || value === undefined) return null;
    if (value instanceof Date && !isNaN(value.getTime())) {
      const hh = String(value.getHours()).padStart(2, "0");
      const mm = String(value.getMinutes()).padStart(2, "0");
      const ss = String(value.getSeconds()).padStart(2, "0");
      return `${hh}:${mm}:${ss}`;
    }
    if (typeof value === "number" && isFinite(value)) {
      // Use fractional part only to get time of day
      const fraction = value % 1;
      const totalSeconds = Math.round(Math.abs(fraction) * 86400);
      const hh = String(Math.floor(totalSeconds / 3600)).padStart(2, "0");
      const mm = String(Math.floor((totalSeconds % 3600) / 60)).padStart(
        2,
        "0"
      );
      const ss = String(totalSeconds % 60).padStart(2, "0");
      return `${hh}:${mm}:${ss}`;
    }
    const s = String(value || "")
      .trim()
      .toLowerCase();
    if (!s) return null;
    const m = s.match(/(\d{1,2})[.:](\d{1,2})(?:[.:](\d{1,2}))?\s*(am|pm)?/);
    if (m) {
      let hh = parseInt(m[1], 10);
      const mm = parseInt(m[2], 10);
      const ss = m[3] ? parseInt(m[3], 10) : 0;
      const ap = m[4];
      if (ap === "pm" && hh < 12) hh += 12;
      if (ap === "am" && hh === 12) hh = 0;
      return `${String(hh).padStart(2, "0")}:${String(mm).padStart(
        2,
        "0"
      )}:${String(ss).padStart(2, "0")}`;
    }
    return null;
  };

  const toNumberSafe = (v) => {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number") return isNaN(v) ? null : v;
    const s = String(v)
      .replace(/[,]/g, "")
      .replace(/[^\d.\-]/g, "");
    const n = parseFloat(s);
    return isNaN(n) ? null : n;
  };

  const normStr = (v) =>
    v === null || v === undefined
      ? null
      : String(v)
          .replace(/\r?\n|\t/g, " ")
          .replace(/\s{2,}/g, " ")
          .trim();

  try {
    const workbook = new ExcelJS.Workbook();
    if (req.file.buffer && req.file.buffer.length) {
      await workbook.xlsx.load(req.file.buffer);
    } else if (req.file.path) {
      await workbook.xlsx.readFile(req.file.path);
    } else {
      return res
        .status(400)
        .json({ error: "Uploaded file has no buffer or path" });
    }

    const sheet =
      workbook.worksheets && workbook.worksheets.length
        ? workbook.worksheets[0]
        : null;
    if (!sheet) {
      if (req.file.path) await cleanupFile(req.file.path);
      return res
        .status(400)
        .json({ error: "No worksheet found in uploaded workbook" });
    }

    // iterate rows, skip last 3 rows (user requirement)
    const startRow = 3;
    const endRow = Math.max(startRow, sheet.rowCount - 3); // skip last 3 rows
    const rowsToInsert = [];
    const datesSet = new Set();

    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber < startRow) return;
      if (rowNumber > endRow) return; // skip last 3 rows

      const cellVal = (n) => {
        try {
          const v = row.getCell(n).value;
          if (v && typeof v === "object") {
            if (v.result !== undefined) return v.result;
            if (v.text !== undefined) return v.text;
            if (Array.isArray(v.richText))
              return v.richText.map((r) => r.text || "").join("");
          }
          return v;
        } catch (e) {
          return null;
        }
      };

      const dateRaw = cellVal(1);
      const date = parseExcelDateToMySQL(dateRaw);
      if (!date) return; // skip invalid-date rows

      const glue_speder_no = cellVal(2) ?? null;
      const shift = cellVal(3) ?? null;
      const time = parseExcelTimeToMySQL(cellVal(4));

      const after_gluing_core_wt_gm_d = toNumberSafe(cellVal(5));
      const initial_time_core_wt_gm_d = toNumberSafe(cellVal(6));
      const glue_weight_gm_d = toNumberSafe(cellVal(7));
      const total_glue_wt_d = toNumberSafe(cellVal(8));

      const after_gluing_core_wt_gm_s = toNumberSafe(cellVal(9));
      const initial_time_core_wt_gm_s = toNumberSafe(cellVal(10));
      const glue_weight_gm_s = toNumberSafe(cellVal(11));

      const production = cellVal(12) ?? null;
      const brand = cellVal(13) ?? null;
      const ven_temp = toNumberSafe(cellVal(14));
      const ven_mc = toNumberSafe(cellVal(15));
      const scarf_p_mc = toNumberSafe(cellVal(16));
      const taping_p_mc = toNumberSafe(cellVal(17));
      const brazilian_p_mc = toNumberSafe(cellVal(18));
      const scraf_p_temp = toNumberSafe(cellVal(19));
      const brazilian_p_temp = toNumberSafe(cellVal(20));
      const taping_p_temp = toNumberSafe(cellVal(21));
      const f_p_mc = toNumberSafe(cellVal(22));
      const finger_imp = toNumberSafe(cellVal(23));

      const brazilian_tap1 = toNumberSafe(cellVal(24));
      const brazilian_tap2 = toNumberSafe(cellVal(25));

      const face_mc = toNumberSafe(cellVal(26));
      const face_panel_mc = toNumberSafe(cellVal(27));
      const pfg_temp = toNumberSafe(cellVal(28));
      const pfr_temp = toNumberSafe(cellVal(29));
      const after_glue_tmp = toNumberSafe(cellVal(30));
      const gl_temp = toNumberSafe(cellVal(31));
      const species = cellVal(32) ?? null;
      const temp = toNumberSafe(cellVal(33));
      const humidity = toNumberSafe(cellVal(34));
      const gl_mc = toNumberSafe(cellVal(35));
      const single_line = toNumberSafe(cellVal(36));
      const inner_line = toNumberSafe(cellVal(37));
      const ft = cellVal(38) ?? null;
      const pf_g_ft = toNumberSafe(cellVal(39));
      const ppt_time = toNumberSafe(cellVal(40));
      const after_pp_temp = toNumberSafe(cellVal(41));
      const pp_bond = cellVal(42) ?? null;
      const c_grade = cellVal(43) ?? null;
      const remarks = cellVal(44) ?? null;
      const month = cellVal(45) ?? null;

      rowsToInsert.push([
        date,
        normStr(glue_speder_no),
        normStr(shift),
        time,
        after_gluing_core_wt_gm_d,
        initial_time_core_wt_gm_d,
        glue_weight_gm_d,
        total_glue_wt_d,
        after_gluing_core_wt_gm_s,
        initial_time_core_wt_gm_s,
        glue_weight_gm_s,
        normStr(production),
        normStr(brand),
        ven_temp,
        ven_mc,
        scarf_p_mc,
        taping_p_mc,
        brazilian_p_mc,
        scraf_p_temp,
        brazilian_p_temp,
        taping_p_temp,
        f_p_mc,
        finger_imp,
        brazilian_tap1,
        brazilian_tap2,
        face_mc,
        face_panel_mc,
        pfg_temp,
        pfr_temp,
        after_glue_tmp,
        gl_temp,
        normStr(species),
        temp,
        humidity,
        gl_mc,
        single_line,
        inner_line,
        normStr(ft),
        pf_g_ft,
        ppt_time,
        after_pp_temp,
        normStr(pp_bond),
        normStr(c_grade),
        normStr(remarks),
        normStr(month),
      ]);

      datesSet.add(date);
    });

    if (!rowsToInsert.length) {
      if (req.file.path) await cleanupFile(req.file.path);
      return res.status(400).json({
        error:
          "No valid rows found to insert (rows must have valid date in column 1)",
      });
    }

    // ---------- DB operations ----------
    const datesArray = Array.from(datesSet);
    let dbConn;
    let inserted = 0;
    try {
      dbConn = await pool.getConnection();
      await dbConn.beginTransaction();

      if (datesArray.length) {
        // build placeholders safely
        const placeholders = datesArray.map(() => "?").join(",");
        const deleteSql = `DELETE FROM glue_data WHERE date IN (${placeholders})`;
        await dbConn.query(deleteSql, datesArray);
      }

      const chunkSize = 500;
      const insertSql = `
        INSERT INTO glue_data (
          date, glue_speder_no, shift, time, after_gluing_core_wt_gm_d,
          initial_time_core_wt_gm_d, glue_weight_gm_d, total_glue_wt_d,
          after_gluing_core_wt_gm_s, initial_time_core_wt_gm_s, glue_weight_gm_s,
          production, brand, ven_temp, ven_mc, scarf_p_mc, taping_p_mc, brazilian_p_mc,
          scraf_p_temp, brazilian_p_temp, taping_p_temp, f_p_mc, finger_imp,
          brazilian_tap1, brazilian_tap2, face_mc, face_panel_mc, pfg_temp, pfr_temp,
          after_glue_tmp, gl_temp, species, temp, humidity, gl_mc, single_line,
          inner_line, ft, pf_g_ft, ppt_time, after_pp_temp, pp_bond, c_grade, remarks, month
        ) VALUES ?
      `;

      for (let i = 0; i < rowsToInsert.length; i += chunkSize) {
        const chunk = rowsToInsert.slice(i, i + chunkSize);
        const [result] = await dbConn.query(insertSql, [chunk]);
        inserted +=
          (result && (result.affectedRows || chunk.length)) || chunk.length;
      }

      await dbConn.commit();

      return res.json({
        success: true,
        message: "Deleted existing dates and inserted file rows",
        datesProcessed: datesArray,
        insertedRows: inserted,
        totalRowsRead: rowsToInsert.length,
      });
    } catch (txErr) {
      if (dbConn) {
        try {
          await dbConn.rollback();
        } catch (e) {
          console.error("Rollback error:", e);
        }
      }
      console.error("DB transaction error:", txErr);
      return res.status(500).json({
        error: "DB transaction failed",
        details: txErr && (txErr.message || String(txErr)),
      });
    } finally {
      if (dbConn)
        try {
          dbConn.release();
        } catch (_) {}
      if (req.file.path)
        try {
          await cleanupFile(req.file.path);
        } catch (_) {}
    }
  } catch (err) {
    console.error("Processing error:", err && (err.stack || err));
    if (req.file && req.file.path) {
      try {
        await cleanupFile(req.file.path);
      } catch (_) {}
    }
    return res.status(500).json({
      error: "Failed to process Excel file",
      details: err && (err.message || String(err)),
    });
  }
});
(async () => {
  try {
    const conn = await pool.getConnection();
    console.log("✅ MySQL Connected");
    conn.release();
  } catch (err) {
    console.error("❌ MySQL Connection Error:", err.message);
  }
})();
app.listen(8080, () => console.log("sever started!"));
