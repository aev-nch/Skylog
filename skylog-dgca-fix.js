
/* SkyLog DGCA importer and dashboard fix
   Developed by Nachiketh S Ram
*/
(() => {
  'use strict';

  const looksLikeDGCAFixed = rows => {
    let hits = 0;

    for (const r of rows || []) {
      if (!Array.isArray(r)) continue;

      const date = parseDate(r[2] || r[1]);
      const type = String(r[3] ?? '').trim();
      const reg = String(r[4] ?? '').trim();
      const from = cleanAirport(r[8]);
      const to = cleanAirport(r[9]);

      if (date && type && reg && from && to) hits++;
    }

    return hits >= 2;
  };

  // Extract the total landing count from DGCA Remarks.
  const extractTotalLandings = value => {
    if (value == null || String(value).trim() === '') {
      return null;
    }

    const text = String(value).toLowerCase();

    // Explicit day/night split: add both, without assuming a split.
    const dayPatterns = [
      /\b(\d+)\s*(?:day|daytime)\s*(?:landings?|ldg)\b/i,
      /\b(?:day|daytime)\s*(?:landings?|ldg)?\s*[:= -]\s*(\d+)\b/i
    ];

    const nightPatterns = [
      /\b(\d+)\s*(?:night|nighttime)\s*(?:landings?|ldg)\b/i,
      /\b(?:night|nighttime)\s*(?:landings?|ldg)?\s*[:= -]\s*(\d+)\b/i
    ];

    const findNumber = patterns => {
      for (const pattern of patterns) {
        const match = text.match(pattern);
        if (match) return Number(match[1]);
      }
      return null;
    };

    const day = findNumber(dayPatterns);
    const night = findNumber(nightPatterns);

    if (day !== null || night !== null) {
      return (day || 0) + (night || 0);
    }

    // DGCA examples:
    // Landings: 1;
    // Landings: 3;
    // 4 landings
    // 5 LDG
    // LDG: 4

    const patterns = [
      /\blandings?\s*[:= -]?\s*(\d+)\b/i,
      /\b(\d+)\s*(?:total\s*)?landings?\b/i,
      /\b(\d+)\s*ldg\b/i,
      /\bldg\s*[:= -]?\s*(\d+)\b/i
    ];

    for (const pattern of patterns) {
      const match = text.match(pattern);
      if (match) return Number(match[1]);
    }

    return null;
  };

  // Total landings for one flight.
  const totalLandingsForFlight = flight => {
    const fromRemarks = extractTotalLandings(
      flight?.remarks
    );

    if (fromRemarks !== null) return fromRemarks;

    if (
      flight?.totalLandings !== undefined &&
      flight?.totalLandings !== null &&
      flight?.totalLandings !== ''
    ) {
      const saved = Number(flight.totalLandings);

      if (Number.isFinite(saved) && saved >= 0) {
        return saved;
      }
    }

    return Math.max(
      0,
      Number(flight?.dayLandings || 0) +
      Number(flight?.nightLandings || 0)
    );
  };

  // Total across the complete logbook.
  const calculateTotalLandings = flights => {
    return (flights || []).reduce(
      (sum, flight) => sum + totalLandingsForFlight(flight),
      0
    );
  };

  const parseDGCAFixed = rows => {
    const flights = [];

    for (const row of rows || []) {
      if (!Array.isArray(row)) continue;

      const date = parseDate(row[2] || row[1]);
      const type = String(row[3] ?? '').trim();
      const reg = String(row[4] ?? '').trim().toUpperCase();

      const from = cleanAirport(row[8]);
      const to = cleanAirport(row[9]);

      if (!date || !type || !reg || !from || !to) {
        continue;
      }

      // K = Flight Departure Time.
      const off = normalizeTime(row[10]);

      // M = Flight Arrival Time.
      const on = normalizeTime(row[12]);

      const validClock = v =>
        /^([01]\d|2[0-3]):[0-5]\d$/.test(v);

      const offTime = validClock(off) ? off : '';
      const onTime = validClock(on) ? on : '';

      const arrivalDate = parseDate(
        row[11] || row[2] || row[1]
      );

      let derived = 0;

      if (offTime && onTime) {
        const dayDelta = arrivalDate && date
          ? Math.round(
              (
                Date.parse(arrivalDate + 'T00:00:00Z') -
                Date.parse(date + 'T00:00:00Z')
              ) / 86400000
            )
          : 0;

        derived = Math.max(
          0,
          dayDelta * 1440 +
          clockMins(onTime) -
          clockMins(offTime)
        );

        if (!dayDelta && derived === 0) {
          derived =
            (
              clockMins(onTime) -
              clockMins(offTime) +
              1440
            ) % 1440;
        }
      }

      // Separate DGCA aircraft-time categories.
      const categoryMinutes = row
        .slice(13, 27)
        .reduce(
          (sum, value) => sum + importMins(value),
          0
        );

      const duration = derived || categoryMinutes;

      // G = Pilot-in-Command.
      // H = Co-pilot or Student.
      const names = [row[6], row[7]]
        .map(v => String(v ?? '').trim())
        .filter(v => v && v.toUpperCase() !== 'SELF');

      const pic = [...new Set(names)].join(' / ');

      const role = names.length >= 2
        ? 'Dual'
        : names.length === 1
          ? 'Solo'
          : 'Review';

      const aircraft = db.aircraft.find(
        a => String(a.reg || '').toUpperCase() === reg
      );

      const exercise = String(row[30] ?? '').trim();
      const remarksText = String(row[32] ?? '').trim();
      const comment = String(row[35] ?? '').trim();

      const remarks = [
        exercise,
        remarksText,
        comment
      ].filter(v => v && v !== ' ').join(' · ');

      // Extract count specifically from the DGCA Remarks column.
      const totalLandings = extractTotalLandings(remarksText);

      flights.push({
        id: uid(),
        date,
        from,
        to,
        off: offTime,
        on: onTime,
        duration,

        aircraftId: aircraft?.id || '',
        aircraftType: type,
        aircraftReg: reg,

        pic,
        role,

        // Keep day/night unknown unless separately recorded.
        dayLandings: 0,
        nightLandings: 0,

        // Store the day/night-independent total.
        totalLandings,

        xc: importMins(row[31]),
        instrument:
          importMins(row[27]) +
          importMins(row[28]),

        remarks,
        source: 'DGCA Excel',
        needsReview: !duration || role === 'Review'
      });
    }

    return flights;
  };

  // Expose helpers for other SkyLog sections and testing.
  window.extractDGCAFlightLandings = extractTotalLandings;

  window.getSkyLogTotalLandings = () =>
    calculateTotalLandings(db?.flights || []);

  // DGCA import.
  window.handleImport = async function(event) {
    const file = event.target.files?.[0];

    event.target.value = '';

    if (!file) return;

    try {
      if (file.name.toLowerCase().endsWith('.json')) {
        const data = JSON.parse(await file.text());

        if (
          data.version === 1 &&
          Array.isArray(data.flights)
        ) {
          if (
            confirm(
              `Restore full backup? This replaces current SkyLog data (${db.flights.length} flights).`
            )
          ) {
            db = { ...fresh(), ...data };
            save();
            applyTheme();
            render();
          }

          return;
        }

        throw new Error(
          'JSON file is not a recognised SkyLog backup.'
        );
      }

      let sheets = [];

      if (/\.csv$/i.test(file.name)) {
        const rows = parseCSV(await file.text());
        sheets = [{ name: 'CSV', rows }];
      } else {
        if (!window.XLSX) {
          await loadScript(
            'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'
          );
        }

        if (!window.XLSX) {
          throw new Error(
            'Excel reader could not load. Try again when online.'
          );
        }

        const workbook = XLSX.read(
          await file.arrayBuffer(),
          {
            type: 'array',
            cellDates: true,
            raw: true
          }
        );

        for (const name of workbook.SheetNames) {
          const rows = XLSX.utils.sheet_to_json(
            workbook.Sheets[name],
            {
              header: 1,
              defval: '',
              raw: true
            }
          );

          if (rows.length) {
            sheets.push({ name, rows });
          }
        }
      }

      let best = null;

      for (const sheet of sheets) {
        if (!looksLikeDGCAFixed(sheet.rows)) continue;

        const parsed = parseDGCAFixed(sheet.rows);

        if (
          parsed.length &&
          (!best || parsed.length > best.parsed.length)
        ) {
          best = {
            name: sheet.name,
            parsed
          };
        }
      }

      if (!best) {
        throw new Error(
          'Could not identify the DGCA Excel layout. Use the original DGCA workbook.'
        );
      }

      pendingImport = best.parsed;

      // Automatically add aircraft and crew.
      const addFromDGCA = flights => {
        db.aircraft = Array.isArray(db.aircraft)
          ? db.aircraft
          : [];

        db.crew = Array.isArray(db.crew)
          ? db.crew
          : [];

        const norm = value =>
          String(value ?? '')
            .trim()
            .replace(/\s+/g, ' ');

        const key = value => norm(value).toUpperCase();

        const makeId = () =>
          typeof uid === 'function'
            ? uid()
            : 'dgca-' + Math.random()
                .toString(36)
                .slice(2, 10);

        for (const flight of flights) {
          const reg = key(flight.aircraftReg || '');
          const type = norm(flight.aircraftType || '');

          if (
            reg &&
            !db.aircraft.some(
              item => key(
                item.reg ||
                item.registration ||
                item.tailNumber
              ) === reg
            )
          ) {
            db.aircraft.push({
              id: makeId(),
              name: type ? `${type} · ${reg}` : reg,
              type,
              aircraftType: type,
              reg,
              registration: reg,
              source: 'DGCA Excel'
            });
          }

          const names = String(flight.pic || '')
            .split('/')
            .map(norm)
            .filter(
              name => name && key(name) !== 'SELF'
            );

          for (const name of names) {
            if (
              !db.crew.some(
                item => key(
                  item.name ||
                  item.fullName ||
                  item.crewName
                ) === key(name)
              )
            ) {
              db.crew.push({
                id: makeId(),
                name,
                fullName: name,
                role: 'Pilot / Instructor',
                type: 'Pilot / Instructor',
                source: 'DGCA Excel'
              });
            }
          }
        }
      };

      addFromDGCA(pendingImport);
      save();

      const ready = pendingImport.filter(
        f => !f.needsReview
      ).length;

      showImportPreview(
        `${file.name} · DGCA sheet: ${best.name}`,
        ready,
        true
      );

      const previewNotice =
        document.querySelector('#modal .notice');

      if (previewNotice) {
        previewNotice.textContent =
          'DGCA workbook detected. Dates, routes, UTC times, aircraft, crew and landing counts are mapped from DGCA columns. Landing totals are read from Remarks without assuming day or night.';
      }

    } catch (error) {
      alert('Import error: ' + error.message);
    }
  };

  // Import / Export page.
  window.backupPage = function() {
    return `
      <div class="panel">
        <h3 style="margin-top:0">Import / Export</h3>

        <div class="notice">
          <strong>Offline-first storage.</strong>
          Your records stay in this browser on this device.
          Export backups regularly.
        </div>

        <div class="two-col">
          <div>
            <h4>Export</h4>
            <p class="sub">
              Save flights, simulator sessions, aircraft,
              crew, medicals and settings.
            </p>

            <button class="btn primary small"
              onclick="exportBackup()">
              ↓ Download backup
            </button>

            <div style="height:10px"></div>

            <button class="btn small"
              onclick="exportFlightsCSV()">
              ↓ Export flights CSV
            </button>
          </div>

          <div>
            <h4>Import DGCA logbook</h4>
            <p class="sub">
              Import the original DGCA Excel workbook.
            </p>

            <button class="btn primary"
              onclick="document.getElementById('importFile').click()">
              ↑ Choose DGCA file
            </button>
          </div>
        </div>

        <div class="divider"></div>

        <h4>Restore backup</h4>
        <button class="btn small"
          onclick="document.getElementById('importFile').click()">
          ↑ Restore JSON backup
        </button>

        <div class="divider"></div>

        <button class="btn danger"
          onclick="resetData()">
          Reset all local data
        </button>
      </div>
    `;
  };

  // Homepage with working total landings.
  window.homePage = function() {
    const stats = flightsStats();

    // THIS is the important connection:
    // The home dashboard now reads the actual Remarks-based total.
    const landingTotal = calculateTotalLandings(
      db.flights || []
    );

    stats.landings = landingTotal;

    const experience = stats.air + stats.sim;

    const recent = [...db.flights]
      .sort(
        (a, b) =>
          (b.date || '').localeCompare(a.date || '')
      )
      .slice(0, 3);

    return `
      <section class="view">

        <div class="hero">
          <div class="hero-row">
            <div>
              <div class="eyebrow">
                FLIGHT OPERATIONS · PERSONAL LOG
              </div>

              <h2>Your hours.<br>Your horizon.</h2>

              <p>
                Every sortie is a step forward.
                Keep your journey flight-ready.
              </p>
            </div>

            <div class="hero-stat">
              <div class="hero-stat-label">
                TOTAL EXPERIENCE
              </div>
              <strong>${dur(experience)}</strong>
            </div>
          </div>
        </div>

        <div class="instrument-grid">
          ${instrument(
            dur(stats.solo),
            'SOLO TIME',
            `${dur(stats.dual)} dual`,
            'var(--green)'
          )}

          ${instrument(
            String(landingTotal),
            'LANDINGS',
            'Total · day/night not classified',
            'var(--amber)'
          )}
        </div>

        <div class="quote-strip">
          “A mile of runway will take you anywhere.”
          <span>— SKYLOG</span>
        </div>

        <div class="section-title">
          <h3>Flight profile</h3>
          <span class="eyebrow">LIVE TOTALS</span>
        </div>

        <div class="stats-line">
          <div class="pillstat">
            <b>${dur(stats.xc)}</b>Cross-country
          </div>

          <div class="pillstat">
            <b>${dur(stats.instrument)}</b>Instrument
          </div>

          <div class="pillstat">
            <b>${db.aircraft.length}</b>Aircraft
          </div>

          <div class="pillstat">
            <b>${db.crew.length}</b>Crew / instructors
          </div>
        </div>

        <div class="section-title">
          <h3>Recent flights</h3>

          <button class="btn ghost small"
            onclick="navigate('flights')">
            View all →
          </button>
        </div>

        <div class="activity">
          ${
            recent.length
              ? recent.map((f, i) => flightCard(f, i)).join('')
              : `
                <div class="empty">
                  <strong>Your logbook is ready for take-off.</strong>
                  Add your first flight or import your DGCA logbook.
                </div>
              `
          }
        </div>

        <div class="section-title">
          <h3>Recency watch</h3>

          <button class="btn ghost small"
            onclick="navigate('more');moreTab='recency';render()">
            Manage →
          </button>
        </div>

        <div class="recency-watch-group">
          ${recencyCards()}
          ${medicalRecencyCards(false)}
        </div>

      </section>
    `;
  };

  // Accent colour selector.
  window.setAccent = function(accent) {
    db.settings.accent = accent;
    document.body.dataset.accent = accent;

    save();
    applyTheme();
    render();
  };

  window.settingsPage = function() {
    const theme = db.settings.theme || 'night';
    const accent = db.settings.accent || 'blue';

    const choices = [
      ['blue', 'Aviation blue', '#64b5ff'],
      ['cyan', 'Cyan', '#55d9e8'],
      ['purple', 'Violet', '#b49aff'],
      ['mint', 'Mint', '#5cdda5'],
      ['amber', 'Amber', '#ffc66d']
    ];

    return `
      <div class="panel">
        <h3 style="margin-top:0">Appearance</h3>

        <p class="sub">
          Choose the SkyLog atmosphere.
        </p>

        <div class="theme-options">
          <button class="theme-choice ${theme === 'day' ? 'selected' : ''}"
            onclick="setTheme('day')">
            <span class="theme-swatch day-swatch"></span>
            <b>Day mode</b>
            <small>Clean, bright aviation desk</small>
          </button>

          <button class="theme-choice ${theme === 'night' ? 'selected' : ''}"
            onclick="setTheme('night')">
            <span class="theme-swatch night-swatch"></span>
            <b>Night mode</b>
            <small>Purple-to-black cockpit gradient</small>
          </button>
        </div>

        <div class="divider"></div>

        <h3>Accent colour</h3>

        <div class="accent-options">
          ${choices.map(([id, label, color]) => `
            <button type="button"
              class="accent-choice ${accent === id ? 'selected' : ''}"
              onclick="setAccent('${id}')">

              <span style="background:${color}"></span>
              ${label}
            </button>
          `).join('')}
        </div>

        <div class="divider"></div>

        <h3>Time display</h3>

        <p class="sub">
          Flight times are UTC in 24-hour HH:MM format.
        </p>
      </div>
    `;
  };

  const style = document.createElement('style');

  style.textContent = `
    body[data-accent="blue"] {
      --accentA:#64b5ff;
      --accentB:#70e1e8;
    }

    body[data-accent="cyan"] {
      --accentA:#55d9e8;
      --accentB:#8cecf0;
    }

    body[data-accent="purple"] {
      --accentA:#b49aff;
      --accentB:#d1a5ff;
    }

    body[data-accent="mint"] {
      --accentA:#5cdda5;
      --accentB:#a2f1cb;
    }

    body[data-accent="amber"] {
      --accentA:#ffc66d;
      --accentB:#ffe0a8;
    }

    .btn.primary {
      background:linear-gradient(
        110deg,
        var(--accentA,#438ff0),
        var(--accentB,#48c8d8)
      ) !important;
    }

    .logo {
      background:linear-gradient(
        145deg,
        var(--accentA,#4b9fff),
        var(--accentB,#65e0e4)
      ) !important;
    }

    .navitem.active {
      color:var(--accentA,#a8dcff) !important;
      border-color:var(--accentA,#64b5ff);
    }

    .route-line {
      background:linear-gradient(
        90deg,
        var(--accentA,#64b5ff),
        var(--accentB,#70e1e8)
      ) !important;
    }

    .accent-options {
      display:flex;
      flex-wrap:wrap;
      gap:8px;
      margin-top:10px;
    }

    .accent-choice {
      display:flex;
      align-items:center;
      gap:8px;
      padding:9px 12px;
      border:1px solid var(--line);
      border-radius:12px;
      background:var(--panel2);
      color:var(--text);
      font-size:12px;
    }

    .accent-choice span {
      width:13px;
      height:13px;
      border-radius:50%;
      display:inline-block;
    }

    .accent-choice.selected {
      border-color:var(--accentA);
    }

    .hero-stat strong {
      font-size:clamp(42px,6vw,56px) !important;
    }

    .recency-watch-group {
      display:grid;
      gap:12px;
    }

    @media(max-width:560px) {
      .shell {
        padding:15px 12px 110px;
      }

      .top {
        gap:8px;
        align-items:center;
      }

      .brand {
        gap:8px;
      }

      .logo {
        width:38px;
        height:38px;
        border-radius:12px;
      }

      .brand h1 {
        font-size:18px;
      }

      .top-right {
        gap:5px;
      }

      .top-right .btn.primary {
        padding:9px 10px;
        font-size:12px;
      }

      .hero-row {
        gap:10px;
      }

      .hero-stat {
        min-width:112px;
      }

      .hero-stat strong {
        font-size:clamp(34px,9vw,44px) !important;
      }
    }
  `;

  document.head.appendChild(style);

  document.querySelector('.backup-action')?.remove();

})();
