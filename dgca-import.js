
/*
 * SKYLOG — DGCA IMPORTER
 * Developed by Nachiketh
 *
 * Supports:
 * - DGCA CSV and Excel imports
 * - Multi-row DGCA headings
 * - Merged Excel headings
 * - Multiple worksheet detection
 * - Correct departure and arrival mapping
 * - Aircraft and registration mapping
 * - Flight role and time categories
 * - Day/night landing counts
 * - HH:MM duration display
 * - Preview before importing
 *
 * Compatible with existing SkyLog index.html.
 */

(function () {
  "use strict";

  const $ = id => document.getElementById(id);
  const txt = v => String(v ?? "").trim();

  function clean(v) {
    return txt(v)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-z0-9]/g, "");
  }

  // Display minutes as HH:MM throughout SkyLog.
  function formatHHMM(value) {
    const n = Math.max(0, Math.round(Number(value) || 0));
    return String(Math.floor(n / 60)).padStart(2, "0") +
      ":" + String(n % 60).padStart(2, "0");
  }

  // Replace the existing global formatter.
  window.mins = formatHHMM;

  function csvRows(input) {
    const rows = [];
    let row = [];
    let cell = "";
    let quoted = false;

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

  /*
   * Build combined headings from multiple rows.
   * Carry only known merged parent headings horizontally.
   */
  function flattenHeaders(rows, end) {
    const start = Math.max(0, end - 4);
    const matrix = rows.slice(start, end + 1)
      .map(r => Array.isArray(r) ? r.map(txt) : []);

    const width = Math.max(0, ...matrix.map(r => r.length));

    const parents = [
      "departure",
      "arrival",
      "single engined aircraft",
      "multi engined aircraft",
      "single-engined aircraft",
      "multi-engined aircraft",
      "instrument",
      "take off",
      "take offs",
      "landing",
      "landings",
      "flight"
    ];

    for (const row of matrix) {
      let carry = "";

      for (let c = 0; c < width; c++) {
        const value = row[c] || "";

        if (value) {
          carry = value;
        } else if (
          carry &&
          parents.some(p => clean(carry).includes(clean(p)))
        ) {
          row[c] = carry;
        }
      }
    }

    const result = [];

    for (let c = 0; c < width; c++) {
      const parts = [];

      for (let r = 0; r < matrix.length; r++) {
        const value = txt(matrix[r][c]);

        if (
          value &&
          clean(value) !== clean(parts[parts.length - 1] || "")
        ) {
          parts.push(value);
        }
      }

      result.push(parts.join(" "));
    }

    return result;
  }

  const aliases = {
    date: [
      "dateofflight",
      "flightdate"
    ],

    aircraft: [
      "aircrafttype",
      "aeroplanetype"
    ],

    registration: [
      "regvtno",
      "regno",
      "registration",
      "aircraftregistration"
    ],

    pic: [
      "pilotincommand",
      "picname"
    ],

    student: [
      "copilotorstudent",
      "student"
    ],

    departure: [
      "departurefrom",
      "from"
    ],

    arrival: [
      "departureto",
      "destination",
      "to"
    ],

    offBlock: [
      "offblock",
      "atd",
      "timeofdeparture"
    ],

    onBlock: [
      "onblock",
      "ata",
      "timeofarrival"
    ],

    remarks: [
      "instructionalexercises",
      "remarks",
      "exercises",
      "comments"
    ]
  };

  /*
   * Exact heading matches first.
   * Short words such as "to", "from", "pic" must
   * NEVER be matched as arbitrary substrings.
   */
  function findColumn(headers, names) {
    const normalized = headers.map(clean);
    const terms = names.map(clean);

    const exact = normalized.findIndex(h =>
      terms.includes(h)
    );

    if (exact >= 0) return exact;

    return normalized.findIndex(h =>
      terms.some(term =>
        term.length >= 5 && h.includes(term)
      )
    );
  }

  function findHeader(rows) {
    let best = {
      index: -1,
      score: 0,
      headers: []
    };

    for (let i = 0; i < Math.min(rows.length, 35); i++) {
      const headers = flattenHeaders(rows, i);

      let score = 0;

      for (const key of Object.keys(aliases)) {
        if (findColumn(headers, aliases[key]) >= 0) {
          score++;
        }
      }

      if (score > best.score) {
        best = {
          index: i,
          score,
          headers
        };
      }
    }

    return best;
  }

  function get(row, index) {
    return index >= 0 ? row[index] ?? "" : "";
  }

  function parseDate(value) {
    if (!value) return "";

    if (value instanceof Date && !isNaN(value)) {
      return value.toISOString().slice(0, 10);
    }

    if (typeof value === "number" && value > 20000) {
      const d = new Date(
        Date.UTC(1899, 11, 30) + value * 86400000
      );

      return d.toISOString().slice(0, 10);
    }

    const s = txt(value);

    let m = s.match(
      /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/
    );

    if (m) {
      let year = Number(m[3]);

      if (year < 100) {
        year += year < 50 ? 2000 : 1900;
      }

      return [
        year,
        String(Number(m[2])).padStart(2, "0"),
        String(Number(m[1])).padStart(2, "0")
      ].join("-");
    }

    m = s.match(
      /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/
    );

    if (m) {
      return [
        m[1],
        String(Number(m[2])).padStart(2, "0"),
        String(Number(m[3])).padStart(2, "0")
      ].join("-");
    }

    const d = new Date(s);

    return isNaN(d)
      ? ""
      : d.toISOString().slice(0, 10);
  }

  /*
   * DGCA decimal-hour values are converted to minutes.
   * Examples:
   * 0.7  = 42 minutes
   * 0.8  = 48 minutes
   * 1.0  = 60 minutes
   * 1:18 = 78 minutes
   */
  function durationMinutes(value) {
    if (value == null || value === "") return 0;

    const s = txt(value);

    const hm = s.match(/^(\d{1,3}):(\d{2})$/);

    if (hm) {
      return Number(hm[1]) * 60 + Number(hm[2]);
    }

    const hours = s.match(
      /^(\d+(?:\.\d+)?)\s*h(?:ours?)?$/i
    );

    if (hours) {
      return Math.round(Number(hours[1]) * 60);
    }

    const mixed = s.match(
      /(\d+(?:\.\d+)?)\s*h.*?(\d+)\s*m/i
    );

    if (mixed) {
      return Math.round(
        Number(mixed[1]) * 60 + Number(mixed[2])
      );
    }

    if (/^\d+(?:\.\d+)?$/.test(s)) {
      return Math.round(Number(s) * 60);
    }

    return 0;
  }

  function categoryColumns(headers) {
    const result = [];

    headers.forEach((header, index) => {
      const h = clean(header);

      if (!h) return;

      const engine = /singleengine|multiengine/.test(h);
      const role = /pic|dual|copilot|student/.test(h);

      if (engine && role) {
        result.push({
          index,
          header,
          key: h
        });
      }
    });

    return result;
  }

  function chooseFlightTime(row, categories, role) {
    const preferred = /solo|pic|picus/i.test(role)
      ? ["pic", "dual", "copilot", "student"]
      : ["dual", "copilot", "student", "pic"];

    const breakdown = [];

    for (const c of categories) {
      const amount = durationMinutes(row[c.index]);

      if (amount > 0) {
        breakdown.push(
          c.header + ": " + txt(row[c.index])
        );
      }
    }

    // Do not add PIC + Dual together: that could double-count.
    for (const wanted of preferred) {
      const matches = categories.filter(c =>
        c.key.includes(wanted)
      );

      const amount = matches.reduce(
        (sum, c) => sum + durationMinutes(row[c.index]),
        0
      );

      if (amount > 0) {
        return {
          airborne: amount,
          breakdown: breakdown.join(" | ")
        };
      }
    }

    return {
      airborne: 0,
      breakdown: breakdown.join(" | ")
    };
  }

  function countColumns(headers, terms) {
    return headers
      .map((h, index) => ({
        h: clean(h),
        index
      }))
      .filter(x =>
        terms.some(t => x.h.includes(t))
      );
  }

  function buildFlightRows(rows) {
    const header = findHeader(rows);

    if (header.index < 0 || header.score < 3) {
      throw new Error(
        "DGCA headings not recognised. Select the detailed flight entries worksheet."
      );
    }

    const headers = header.headers;
    const map = {};

    for (const key in aliases) {
      map[key] = findColumn(headers, aliases[key]);
    }

    const categories = categoryColumns(headers);

    const dayColumns = countColumns(
      headers,
      ["daylanding", "dayldg"]
    );

    const nightColumns = countColumns(
      headers,
      ["nightlanding", "nightldg"]
    );

    const actualInstrument = headers.findIndex(h => {
      const n = clean(h);
      return n.includes("actualinstrument");
    });

    const records = [];

    for (
      let i = header.index + 1;
      i < rows.length;
      i++
    ) {
      const row = rows[i];

      if (!row || !row.some(v => txt(v))) continue;

      const date = parseDate(get(row, map.date));
      const aircraft = txt(get(row, map.aircraft));
      const registration = txt(get(row, map.registration));

      if (!date || !registration) continue;

      const pic = txt(get(row, map.pic));
      const student = txt(get(row, map.student));

      let role = "Dual";

      if (/solo/i.test(student)) {
        role = "Solo";
      } else if (/picus/i.test(student)) {
        role = "PICUS";
      } else if (/co.?pilot/i.test(student)) {
        role = "Co-pilot";
      }

      const time = chooseFlightTime(
        row,
        categories,
        role
      );

      const departure = txt(get(row, map.departure));
      const arrival = txt(get(row, map.arrival));

      const dayLandings = dayColumns.reduce(
        (sum, c) =>
          sum + (parseInt(row[c.index], 10) || 0),
        0
      );

      const nightLandings = nightColumns.reduce(
        (sum, c) =>
          sum + (parseInt(row[c.index], 10) || 0),
        0
      );

      const remarks = [
        txt(get(row, map.remarks)),
        time.breakdown
          ? "DGCA time breakdown: " + time.breakdown
          : ""
      ].filter(Boolean).join(" | ");

      const instrument = durationMinutes(
        get(row, actualInstrument)
      );

      records.push({
        date,
        aircraft,
        registration,
        role,
        pic: pic || student,
        departure,
        arrival,
        offBlock: "",
        onBlock: "",
        airborne: time.airborne,
        dayLandings,
        nightLandings,
        instrument,
        xc: 0,

        // Only mark XC when explicitly indicated.
        crossCountry: /\bcross[\s-]?country\b|\bxc\b/i.test(
          txt(get(row, map.remarks))
        ) ? "Yes" : "No",

        remarks
      });
    }

    return {
      records,
      headers,
      score: header.score,
      categories: categories.length
    };
  }

  function escapeHTML(value) {
    return String(value ?? "").replace(
      /[&<>"']/g,
      c => ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#39;"
      })[c]
    );
  }

  function showPreview(records, info) {
    const sample = records.slice(0, 30);

    $("preview").innerHTML = `
      <h3>DGCA Import Preview</h3>

      <p class="muted">
        ${records.length} flight records detected.
        ${info.categories} time-category columns found.
      </p>

      <p class="muted">
        Check route, aircraft, time and landing counts
        before importing.
      </p>

      <div style="overflow:auto">
        <table>
          <thead>
            <tr>
              <th>Date</th>
              <th>Aircraft</th>
              <th>Registration</th>
              <th>PIC</th>
              <th>Route</th>
              <th>Role</th>
              <th>Airborne</th>
              <th>Landings</th>
            </tr>
          </thead>

          <tbody>
            ${sample.map(f => `
              <tr>
                <td>${escapeHTML(f.date)}</td>
                <td>${escapeHTML(f.aircraft)}</td>
                <td>${escapeHTML(f.registration)}</td>
                <td>${escapeHTML(f.pic)}</td>
                <td>
                  ${escapeHTML(f.departure)}
                  –
                  ${escapeHTML(f.arrival)}
                </td>
                <td>${escapeHTML(f.role)}</td>
                <td>${formatHHMM(f.airborne)}</td>
                <td>
                  ${f.dayLandings + f.nightLandings}
                </td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>

      <div class="actions">
        <button class="primary" onclick="commitImport()">
          Import ${records.length} flights
        </button>

        <button onclick="cancelDGCAImport()">
          Cancel
        </button>
      </div>
    `;
  }

  window.cancelDGCAImport = function () {
    pending = [];
    $("preview").innerHTML = "";
    $("importStatus").textContent = "Import cancelled.";
  };

  window.startImport = async function () {
    const file = $("importFile").files[0];

    if (!file) {
      return alert("Choose a file first.");
    }

    $("importStatus").textContent = "Reading DGCA file...";
    $("preview").innerHTML = "";
    pending = [];

    try {
      const ext = file.name.split(".").pop().toLowerCase();
      let parsed;

      if (ext === "csv") {
        parsed = buildFlightRows(
          csvRows(await file.text())
        );
      } else if (ext === "xlsx" || ext === "xls") {
        if (!window.XLSX) {
          throw new Error(
            "Excel reader unavailable. Reload while connected to the internet."
          );
        }

        const workbook = XLSX.read(
          await file.arrayBuffer(),
          {
            type: "array",
            cellDates: true
          }
        );

        let best = null;

        for (const sheetName of workbook.SheetNames) {
          const sheet = workbook.Sheets[sheetName];

          const rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: "",
            raw: false,
            dateNF: "dd/mm/yyyy"
          });

          try {
            const candidate = buildFlightRows(rows);

            if (
              candidate.records.length &&
              (
                !best ||
                candidate.records.length > best.records.length
              )
            ) {
              best = {
                ...candidate,
                sheetName
              };
            }
          } catch (_) {
            // Try the next worksheet.
          }
        }

        if (!best) {
          throw new Error(
            "No worksheet with recognisable DGCA flight entries was found."
          );
        }

        parsed = best;
      } else {
        throw new Error(
          "This importer supports CSV and Excel. PDF files require separate table extraction."
        );
      }

      if (!parsed.records.length) {
        throw new Error(
          "No flight records were detected."
        );
      }

      pending = parsed.records.map(f => ({
        id: uid(),
        ...f
      }));

      $("importStatus").textContent =
        "DGCA format recognised" +
        (parsed.sheetName ? " — " + parsed.sheetName : "") +
        ". Review the preview.";

      showPreview(pending, parsed);

      // Refresh totals and tables using HH:MM formatting.
      if (typeof window.render === "function") {
        window.render();
      }

    } catch (error) {
      $("importStatus").textContent =
        "DGCA import error: " +
        (error && error.message ? error.message : String(error));

      console.error("SkyLog DGCA import:", error);
    }
  };

  console.log("SkyLog DGCA importer loaded successfully.");

  if (typeof window.render === "function") {
    window.render();
  }

})();
