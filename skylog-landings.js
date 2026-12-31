
/* ==========================================
   SKYLOG - AUTOMATIC TOTAL LANDINGS ADD-ON
   Developed by Nachiketh S Ram
   ========================================== */

(() => {
  'use strict';

  /**
   * Extract total landings from remarks.
   *
   * Supported examples:
   * "3 landings"
   * "Landings: 3"
   * "2 day + 1 night landing"
   * "4 LDG"
   * "Day landing 2, Night landing 3"
   */

  function extractTotalLandings(remarks) {
    if (!remarks) return 0;

    const text = String(remarks).toLowerCase();
    const values = [];

    const patterns = [
      /(\d+)\s*(?:day\s*)?(?:night\s*)?landings?\b/gi,
      /\blandings?\s*[:=-]?\s*(\d+)/gi,
      /(\d+)\s*ldg\b/gi
    ];

    for (const pattern of patterns) {
      let match;

      while ((match = pattern.exec(text)) !== null) {
        values.push(Number(match[1]));
      }
    }

    // If multiple descriptions are present, use the largest
    // to avoid counting the same landing twice.
    return values.length ? Math.max(...values) : 0;
  }

  /**
   * Calculate total landings across all flights.
   * Existing day/night values are used when remarks
   * do not contain an explicit landing count.
   */

  function calculateTotalLandings(flights) {
    return (flights || []).reduce((total, flight) => {
      const fromRemarks = extractTotalLandings(
        flight.remarks || flight.remark || ''
      );

      const existing =
        Number(flight.dayLandings || 0) +
        Number(flight.nightLandings || 0);

      return total + (fromRemarks || existing);
    }, 0);
  }

  /**
   * Update landing totals without modifying stored records.
   */

  function updateLandingTotals() {
    if (!window.db || !Array.isArray(window.db.flights)) {
      return;
    }

    const total = calculateTotalLandings(window.db.flights);

    window.skylogTotalLandings = total;

    document.querySelectorAll('[data-skylog-landings]')
      .forEach(element => {
        element.textContent = total;
      });

    window.dispatchEvent(new CustomEvent(
      'skylog:landings-updated',
      { detail: { total } }
    ));
  }

  // Public functions for the main SkyLog app.
  window.extractTotalLandings = extractTotalLandings;
  window.calculateTotalLandings = calculateTotalLandings;
  window.updateLandingTotals = updateLandingTotals;

  // Run after the page loads.
  if (document.readyState === 'loading') {
    document.addEventListener(
      'DOMContentLoaded',
      updateLandingTotals
    );
  } else {
    updateLandingTotals();
  }

  // Recalculate after changes to flight records.
  window.addEventListener('skylog:flights-updated', updateLandingTotals);

  console.info('SkyLog Landings Add-on loaded.');

})();
