
/*
 * SKYLOG — DGCA FORMAT IMPORTER
 * Developed by Nachiketh
 *
 * Supports:
 * - DGCA-style multi-row Excel headings
 * - Merged headings
 * - Multiple workbook sheets
 * - CSV and Excel
 * - Flight date, aircraft, registration, crew and route
 * - Day/night and single/multi-engine time categories
 * - Preview before import
 *
 * Requires XLSX library and SkyLog's existing database.
 */

(function () {
  "use strict";

  const $ = id => document.getElementById(id);

  function clean(value) {
    return String(value ?? "")
      .toLowerCase()
      .replace(/[\r\n]+/g, " ")
      .replace(/[^a-z0-9]/g, "");
  }

  function text(value) {
    return String(value ?? "").trim();
  }

  function csvRows(input) {
    const rows = [];
    let row = [], cell = "", quoted = false;

    for (let i = 0; i < input.length; i++) {
      const c = input[i];

      if (quoted) {
        if (c === '"' && input[i + 1] === '"') {
          cell += '"';
          i++;
        } else if (c === '"') {
          quoted = false;
        } else {
          cell += c;
        }
      } else if (c === '"') {
        quoted = true;
      } else if (c === ",") {
        row.push(cell);
        cell = "";
      } else if (c === "\n") {
        row.push(cell.replace(/\r$/, ""));
        rows.push(row);
        row = [];
        cell = "";
      } else {
        cell += c;
      }
    }

    if (cell || row.length) {
      row.push(cell.replace(/\r$/, ""));
      rows.push(row);
    }

    return rows;
  }

  function flattenHeaders(rows, index) {
    const height = Math.min(5, index + 1);
    const start = Math.max(0, index - height + 1);
    const headers = [];
    const width = Math.max(...rows.slice(start, index + 1).map(r => r.length));

    for (let col = 0; col < width; col++) {
      const parts = [];
      let previous = "";

      for (let r = start; r <= index; r++) {
        let value = text(rows[r]?.[col]);

        // Carry merged Excel headings across columns.
        if (value) previous = value;
        else value = previous;

        if (value && !parts.includes(value)) parts.push(value);
      }

      headers.push(parts.join(" "));
    }

    return headers;
  }

  const aliases = {
    date: ["dateofflight", "flightdate", "date"],
    aircraft: ["aircrafttype", "aeroplanetype", "aircraft"],
    registration: ["registration", "regno", "regn", "aircraftregistration"],
    pic: ["pilotincommand", "picname", "captain", "instructor"],
    copilot: ["copilot", "student", "pilotundertraining", "pilotut"],
    departure: ["from", "departure", "departureaerodrome", "departureairport"],
    arrival: ["to", "arrival", "destination", "arrivalaerodrome"],
    offBlock: ["atd", "departuretime", "timeofdeparture", "offblock"],
    onBlock: ["ata", "arrivaltime", "timeofarrival", "onblock"],
    remarks: ["remarks", "exercise", "exercises", "observation", "comments"]
  };

  function findColumn(headers, names) {
    return headers.findIndex(header => {
      const h = clean(header);
      return names.some(name => h === name || h.includes(name));
    });
  }

  function findHeader(rows) {
    let best = { index: -1, score: 0 };

    for (let i = 0; i < Math.min(rows.length, 35); i++) {
      const headers = flattenHeaders(rows, i);
      let score = 0;

      for (const names of Object.values(aliases)) {
        if (findColumn(headers, names) >= 0) score++;
      }

      if (score > best.score) best = { index: i, score };
    }

    return best;
  }

  function getValue(row, index) {
    return index >= 0 ? row[index] ?? "" : "";
  }

  function parseDate(value) {
    if (!value) return "";

    if (value instanceof Date && !isNaN(value)) {
      return value.toISOString().slice(0, 10);
    }

    const s = text(value);

    // Excel serial date.
    if (typeof value === "number" && value > 20000) {
      const date = new Date(Date.UTC(1899, 11, 30) + value * 86400000);
      return date.toISOString().slice(0, 10);
    }

    let m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);

    if (m) {
      let year = +m[3];
      if (year < 100) year += year < 50 ? 2000 : 1900;

      return [
        year,
        String(+m[2]).padStart(2, "0"),
        String(+m[1]).padStart(2, "0")
      ].join("-");
    }

    const d = new Date(s);
    return isNaN(d) ? "" : d.toISOString().slice(0, 10);
  }

  function minutes(value) {
    if (value == null || value === "") return 0;

    if (value instanceof Date) return 0;

    const s = text(value);

    // Decimal hours, e.g. 1.5 = 90 minutes.
    if (/^\d+(\.\d+)?$/.test(s)) {
      return Math.round(Number(s) * 60);
    }

    // HH:MM.
    const hm = s.match(/^(\d{1,3}):(\d{2})$/);
    if (hm) return +hm[1] * 60 + +hm[2];

    // 1h 20m.
    const h = s.match(/(\d+(?:\.\d+)?)\s*h/i);
    const m = s.match(/(\d+)\s*m/i);

    if (h || m) {
      return Math.round((+(h?.[1] || 0)) * 60 + (+(m?.[1] || 0)));
    }

    return 0;
  }

  function categoryColumns(headers) {
    const result = [];

    headers.forEach((header, index) => {
      const h = clean(header);

      if (!h) return;

      const timeLike =
        /singleengine|multiengine|single|multi/.test(h) &&
        /(day|night)/.test(h) &&
        /(pic|dual|copilot|student|pilot)/.test(h);

      if (timeLike) {
        result.push({ index, header: text(header), key: h });
      }
    });

    return result;
  }

  function chooseFlightTime(row, categories, role) {
    const preferred = /solo|pic|picus|instructor/i.test(role)
      ? ["pic", "dual", "copilot", "student"]
      : ["dual", "pic", "copilot", "student"];

    const chosen = [];
    const breakdown = [];

    for (const category of categories) {
      const value = row[category.index];
      const amount = minutes(value);

      if (amount > 0) {
        breakdown.push(category.header + ": " + text(value));
      }
    }

    // Select one role category, rather than adding PIC and Dual
    // columns together and accidentally double-counting the flight.
    for (const wanted of preferred) {
      const matches = categories.filter(c => c.key.includes(wanted));

      const amount = matches.reduce(
        (sum, c) => sum + minutes(row[c.index]), 0
      );

      if (amount > 0) {
        chosen.push(amount);
        break;
      }
    }

    return {
      airborne: chosen[0] || 0,
      breakdown: breakdown.join(" | ")
    };
  }

  function buildFlightRows(rows) {
    const header = findHeader(rows);

    if (header.index < 0 || header.score < 3) {
      throw new Error(
        "Could not identify DGCA headings. Check that the worksheet contains flight records."
      );
    }

    const headers = flattenHeaders(rows, header.index);

    const map = {};

    for (const key in aliases) {
      map[key] = findColumn(headers, aliases[key]);
    }

    const categories = categoryColumns(headers);

    const records = [];

    for (let i = header.index + 1; i < rows.length; i++) {
      const row = rows[i];

      if (!row || !row.some(v => text(v))) continue;

      const date = parseDate(getValue(row, map.date));
      const aircraft = text(getValue(row, map.aircraft));
      const registration = text(getValue(row, map.registration));

      // Ignore totals, blank rows and non-flight headings.
      if (!date && !registration && !aircraft) continue;
      if (!date || !registration) continue;

      const pic = text(getValue(row, map.pic));
      const copilot = text(getValue(row, map.copilot));

      let role = "Dual";

      if (/solo/i.test(copilot)) role = "Solo";
      else if (/picus|p1.*supervision/i.test(copilot)) role = "PICUS";
      else if (/copilot/i.test(copilot)) role = "Co-pilot";

      const time = chooseFlightTime(row, categories, role);

      const departure = text(getValue(row, map.departure));
      const arrival = text(getValue(row, map.arrival));
      const remarks = text(getValue(row, map.remarks));

      const dayColumns = headers
        .map((h, index) => ({ h: clean(h), index }))
        .filter(x => /day/.test(x.h) && /landing|ldg/.test(x.h));

      const nightColumns = headers
        .map((h, index) => ({ h: clean(h), index }))
        .filter(x => /night/.test(x.h) && /landing|ldg/.test(x.h));

      const dayLandings = dayColumns.reduce(
        (sum, c) => sum + (parseInt(row[c.index], 10) || 0), 0
      );

      const nightLandings = nightColumns.reduce(
        (sum, c) => sum + (parseInt(row[c.index], 10) || 0), 0
      );

      const actualInstrument = headers.findIndex(h =>
        /actualinstrument/.test(clean(h))
      );

      const instrument = minutes(getValue(row, actualInstrument));

      records.push({
        date,
        aircraft,
        registration,
        role,
        pic,
        departure,
        arrival,
        offBlock: text(getValue(row, map.offBlock)),
        onBlock: text(getValue(row, map.onBlock)),
        airborne: time.airborne,
        dayLandings,
        nightLandings,
        instrument,
        xc: 0,
        crossCountry: /cross.?country|navigation|x.?c/i.test(remarks)
          ? "Yes" : "No",
        remarks,
        dgcaTimeBreakdown: time.breakdown
      });
    }

    return {
      records,
      headers,
      score: header.score,
      categories: categories.length
    };
  }

  function preview(records, info) {
    const safe = value => String(value ?? "").replace(
      /[&<>"']/g,
      c => ({
        "&": "&amp;", "<": "&lt;", ">": "&gt;",
        '"': "&quot;", "'": "&#39;"
      })[c]
    );

    const sample = records.slice(0, 15);

    $("preview").innerHTML = `
      <h3>DGCA import preview</h3>
      <p class="muted">
        ${records.length} flight records detected.
        ${info.categories} time-category columns identified.
      </p>
      <p class="muted">
        Please verify the selected time category and landing counts
        before importing.
      </p>
      <div style="overflow:auto">
      <table>
        <thead>
          <tr>
            <th>Date</th><th>Aircraft</th><th>Registration</th>
            <th>PIC</th><th>Route</th><th>Role</th><th>Time</th>
          </tr>
        </thead>
        <tbody>
        ${sample.map(f => `
          <tr>
            <td>${safe(f.date)}</td>
            <td>${safe(f.aircraft)}</td>
            <td>${safe(f.registration)}</td>
            <td>${safe(f.pic)}</td>
            <td>${safe(f.departure)} – ${safe(f.arrival)}</td>
            <td>${safe(f.role)}</td>
            <td>${f.airborne} min</td>
          </tr>
        `).join("")}
        </tbody>
      </table>
      </div>
      <div class="actions">
        <button class="primary" onclick="commitImport()">
          Import ${records.length} flights
        </button>
        <button onclick="cancelDGCAImport()">Cancel</button>
      </div>
    `;
  }

  window.cancelDGCAImport = function () {
    pending = [];
    $("preview").innerHTML = "";
    $("importStatus").textContent = "Import cancelled.";
  };

  // Replace SkyLog's original startImport function.
  window.startImport = async function () {
    const file = $("importFile").files[0];

    if (!file) return alert("Choose a file first.");

    $("importStatus").textContent = "Reading DGCA file...";
    $("preview").innerHTML = "";
    pending = [];

    try {
      const ext = file.name.split(".").pop().toLowerCase();
      let parsed;

      if (ext === "csv") {
        parsed = buildFlightRows(csvRows(await file.text()));
      } else if (ext === "xlsx" || ext === "xls") {
        if (!window.XLSX) {
          throw new Error("Excel library unavailable.");
        }

        const workbook = XLSX.read(
          await file.arrayBuffer(),
          { type: "array", cellDates: true }
        );

        let best = null;

        for (const sheetName of workbook.SheetNames) {
          const sheet = workbook.Sheets[sheetName];

          const rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: "",
            raw: false
          });

          try {
            const candidate = buildFlightRows(rows);

            if (
              candidate.records.length &&
              (!best || candidate.records.length > best.records.length)
            ) {
              best = candidate;
              best.sheetName = sheetName;
            }
          } catch (_) {
            // Try the next worksheet.
          }
        }

        if (!best) {
          throw new Error(
            "No worksheet with recognisable DGCA flight headings was found."
          );
        }

        parsed = best;
      } else {
        throw new Error(
          "This DGCA importer supports CSV and Excel files. PDF needs separate table extraction."
        );
      }

      if (!parsed.records.length) {
        throw new Error("No flight entries were detected.");
      }

      pending = parsed.records.map(f => ({
        id: uid(),
        ...f
      }));

      $("importStatus").textContent =
        "DGCA format recognised" +
        (parsed.sheetName ? " — " + parsed.sheetName : "") +
        ". Review before importing.";

      preview(pending, parsed);

    } catch (error) {
      $("importStatus").textContent =
        "DGCA import error: " + error.message;
    }
  };

  console.log("SkyLog DGCA importer loaded.");
})();
