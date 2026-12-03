// Pure data-transform functions — a JS port of tools/scan_dashboard.py's pandas
// logic, kept deliberately literal (including its quirks, e.g. `x || fallback`
// treating 0 as "missing") so this dashboard's numbers match the Streamlit one
// it's meant to replace, not a reinterpretation of it.
window.WD = (function () {

  function parseTimestamp(value) {
    if (!value) return null;
    const d = new Date(value);
    return Number.isNaN(d.getTime()) ? null : d;
  }

  function localDateStr(d) {
    if (!d) return null;
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function todayStr() {
    return localDateStr(new Date());
  }

  // Attaches _localTs (Date) and localDateStr (YYYY-MM-DD, browser-local) to
  // every event once, up front — mirrors the parsed_timestamp/date columns
  // the Python version computes with pandas.
  function prepareEvents(events) {
    return events.map(e => {
      const ts = parseTimestamp(e.timestamp);
      return { ...e, _localTs: ts, localDateStr: ts ? localDateStr(ts) : null };
    });
  }

  function normalizeLocations(value) {
    if (Array.isArray(value)) return value.map(String).filter(v => v.trim());
    if (value === null || value === undefined || value === '') return [''];
    return [String(value)];
  }

  function statusFromCounts(scanned, expected, required = true) {
    if (!required) return 'not_required';
    if (scanned <= 0) return 'pending';
    if (expected <= 0) return 'extra';
    if (scanned < expected) return 'partial';
    if (scanned === expected) return 'scanned';
    return 'extra';
  }

  function rowsFromReferenceMap(byRef) {
    const rows = [];
    for (const item of Object.values(byRef)) {
      const locations = (item.locations && item.locations.length) ? item.locations : [''];
      for (const location of locations) {
        rows.push({
          location,
          reference: item.reference || '',
          truck: item.truck || '',
          group: item.group || '',
          mainCarrier: item.mainCarrier || '',
          status: item.status || '',
          trolleyCount: Number(item.trolleyCount) || 0,
          scannedCount: Number(item.scannedCount) || 0,
          rfidCount: Number(item.rfidCount) || 0,
          photoCount: Number(item.photoCount) || 0,
          requiresRfid: item.requiresRfid !== false,
          requiresPhoto: item.requiresPhoto !== false,
          rfidStatus: item.rfidStatus || '',
          photoStatus: item.photoStatus || '',
          lastScannedBy: item.lastScannedBy || '',
          lastScannedAt: item.lastScannedAt || '',
          groupedWith: item.groupedWith || '',
          coveredBy: item.coveredBy || ''
        });
      }
    }
    return rows;
  }

  // Reconstructs "what was expected/scanned as of this date" — for today, seeds
  // from the live backend state; for any other date, rebuilds purely from the
  // activity log (expected_reference / split_update / scan_complete events on
  // that date), same as the Python version.
  function buildStateForDate(liveStatus, events, selectedDateStr, groups) {
    const useLiveFallback = selectedDateStr === todayStr();
    let byRef = {};

    if (liveStatus && useLiveFallback) {
      for (const [location, row] of Object.entries(liveStatus)) {
        const ref = String(row.reference || '').trim().toUpperCase();
        if (!ref) continue;
        byRef[ref] = {
          reference: ref, truck: '', group: row.group || '', mainCarrier: row.mainCarrier || '', status: 'pending',
          trolleyCount: Number(row.trolleyCount) || 0, scannedCount: 0,
          rfidCount: 0, photoCount: 0,
          requiresRfid: row.requiresRfid !== false, requiresPhoto: row.requiresPhoto !== false,
          lastScannedBy: '', lastScannedAt: '',
          locations: location ? [location] : []
        };
      }
    }

    const byLocalTs = (a, b) => (a._localTs?.getTime() || 0) - (b._localTs?.getTime() || 0);

    const expectedEvents = events
      .filter(e => e.type === 'expected_reference' && e.localDateStr === selectedDateStr)
      .sort(byLocalTs);
    const hasHistoricalExpectedList = expectedEvents.length > 0;

    if (hasHistoricalExpectedList) {
      byRef = {};
      for (const e of expectedEvents) {
        const ref = String(e.reference || '').trim().toUpperCase();
        if (!ref) continue;
        byRef[ref] = {
          reference: ref, truck: '', group: e.group || '', mainCarrier: e.mainCarrier || '', status: 'pending',
          trolleyCount: Number(e.trolleyCount) || 0, scannedCount: 0,
          rfidCount: 0, photoCount: 0,
          requiresRfid: e.requiresRfid !== false, requiresPhoto: e.requiresPhoto !== false,
          lastScannedBy: '', lastScannedAt: '',
          locations: normalizeLocations(e.locations)
        };
      }
    }

    const splitUpdates = events
      .filter(e => e.type === 'split_update' && e.localDateStr === selectedDateStr)
      .sort(byLocalTs);
    for (const e of splitUpdates) {
      const ref = String(e.reference || '').trim().toUpperCase();
      if (!ref) continue;
      const eventLocations = normalizeLocations(e.locations).filter(Boolean);
      if (!byRef[ref]) {
        byRef[ref] = {
          reference: ref, truck: '', group: '', mainCarrier: '', status: 'pending',
          trolleyCount: Number(e.trolleyCount) || 0, scannedCount: 0,
          lastScannedBy: '', lastScannedAt: '', locations: eventLocations
        };
      }
      const item = byRef[ref];
      item.truck = e.truck || item.truck;
      item.group = e.group || item.group;
      item.mainCarrier = e.mainCarrier || item.mainCarrier;
      if (e.trolleyCount) item.trolleyCount = Number(e.trolleyCount) || item.trolleyCount;
      if (eventLocations.length) item.locations = [eventLocations[eventLocations.length - 1]];
    }

    const scans = events
      .filter(e => e.type === 'scan_complete' && e.localDateStr === selectedDateStr)
      .sort(byLocalTs);
    for (const e of scans) {
      const ref = String(e.reference || '').trim().toUpperCase();
      if (!ref) continue;
      const eventLocations = normalizeLocations(e.locations).filter(Boolean);
      if (!byRef[ref]) {
        byRef[ref] = {
          reference: ref, truck: '', group: '', mainCarrier: '', status: 'pending',
          trolleyCount: Number(e.trolleyCount) || 0, scannedCount: 0,
          rfidCount: 0, photoCount: 0,
          requiresRfid: e.requiresRfid !== false, requiresPhoto: e.requiresPhoto !== false,
          lastScannedBy: '', lastScannedAt: '', locations: eventLocations
        };
      }
      const item = byRef[ref];
      // Highest seen, not last event wins: the RFID gate's events only know
      // the LAN backend's own counts, so a gate scan after a phone/handscanner
      // photo (reported straight to the server) would otherwise drop the
      // scanned/photo count back down. rfidCount is the gate's own figure.
      item.scannedCount = Math.max(Number(e.scannedCount) || 0, Number(item.scannedCount) || 0);
      item.rfidCount = Number(e.rfidCount) || item.rfidCount;
      item.photoCount = Math.max(Number(e.photoCount) || 0, Number(item.photoCount) || 0);
      if (e.requiresRfid !== undefined) item.requiresRfid = e.requiresRfid !== false;
      if (e.requiresPhoto !== undefined) item.requiresPhoto = e.requiresPhoto !== false;
      item.trolleyCount = Number(e.trolleyCount) || item.trolleyCount;
      item.status = e.status || statusFromCounts(item.scannedCount, item.trolleyCount);
      item.lastScannedBy = e.scannerId || item.lastScannedBy;
      item.lastScannedAt = e.timestamp || item.lastScannedAt;
      item.group = e.group || item.group;
      item.mainCarrier = e.mainCarrier || item.mainCarrier;
      if (eventLocations.length) item.locations = [eventLocations[eventLocations.length - 1]];
    }

    for (const item of Object.values(byRef)) {
      // A reference needing neither RFID nor photo has nothing expected of
      // it at all -- overall status should say so directly rather than
      // falling through to "Pending" just because nothing's been scanned.
      const nothingRequired = item.requiresRfid === false && item.requiresPhoto === false;
      // A phone/handscanner photo is a trolley seen too -- same rule as the
      // server's mergeWarehouseScannedCounts (highest of the two, never the
      // sum). Also repairs older days, whose photo events carried no
      // scannedCount of their own.
      item.scannedCount = Math.max(Number(item.scannedCount) || 0, Number(item.photoCount) || 0);
      item.status = nothingRequired
        ? 'not_required'
        : statusFromCounts(Number(item.scannedCount) || 0, Number(item.trolleyCount) || 0);
      item.rfidStatus = statusFromCounts(Number(item.rfidCount) || 0, Number(item.trolleyCount) || 0, item.requiresRfid !== false);
      item.photoStatus = statusFromCounts(Number(item.photoCount) || 0, Number(item.trolleyCount) || 0, item.requiresPhoto !== false);
      if (!nothingRequired && !useLiveFallback && !hasHistoricalExpectedList && (Number(item.scannedCount) || 0) === 0) {
        item.status = 'scheduled';
      }
      item.locations = (item.locations && item.locations.length) ? item.locations.slice(-1) : [];
    }

    applyFustGroups(byRef, groups);
    return rowsFromReferenceMap(byRef);
  }

  // The Fust Planning's "Group with": a member reference travels with its
  // leader (only the leader's code gets scanned). The member counts as
  // scanned as far as its leader is -- leader scanned: member scanned too;
  // leader partly scanned: member partial; leader not yet: member as is.
  function leaderOf(reference, groups) {
    let leader = groups[reference];
    const seen = new Set([reference]);
    while (leader && groups[leader] && !seen.has(leader)) {  // A -> B -> C: C leads
      seen.add(leader);
      leader = groups[leader];
    }
    return leader || '';
  }

  function applyFustGroups(byRef, groups) {
    if (!groups || typeof groups !== 'object') return;
    for (const item of Object.values(byRef)) {
      const ref = String(item.reference || '').toUpperCase();
      const leaderRef = leaderOf(ref, groups);
      if (!leaderRef) continue;
      item.groupedWith = leaderRef;
      const leader = byRef[leaderRef];
      if (!leader || item.status === 'not_required') continue;
      const leaderDone = leader.status === 'scanned' || leader.status === 'extra';
      const leaderStarted = leaderDone || leader.status === 'partial';
      const ownDone = item.status === 'scanned' || item.status === 'extra';
      if (!leaderStarted || ownDone) continue;
      item.coveredBy = leaderRef;
      if (leaderDone) {
        item.scannedCount = Math.max(Number(item.scannedCount) || 0, Number(item.trolleyCount) || 0, 1);
        item.status = 'scanned';
        // Its photo / RFID were taken on the leader: done as far as the
        // leader's are (the Photo / RFID rings counted these members as
        // missing -- 49 / 54 with every reference scanned).
        const full = Math.max(Number(item.trolleyCount) || 0, 1);
        const leaderPhotoDone = leader.requiresPhoto === false || (Number(leader.photoCount) || 0) >= (Number(leader.trolleyCount) || 0);
        const leaderRfidDone = leader.requiresRfid === false || (Number(leader.rfidCount) || 0) >= (Number(leader.trolleyCount) || 0);
        if (leaderPhotoDone) item.photoCount = Math.max(Number(item.photoCount) || 0, full);
        if (leaderRfidDone) item.rfidCount = Math.max(Number(item.rfidCount) || 0, full);
        if (item.photoStatus === 'pending' || item.photoStatus === 'partial') item.photoStatus = leader.photoStatus;
        if (item.rfidStatus === 'pending' || item.rfidStatus === 'partial') item.rfidStatus = leader.rfidStatus;
      } else {
        item.status = 'partial';
      }
      item.lastScannedBy = item.lastScannedBy || `with ${leaderRef}` + (leader.lastScannedBy ? ` (${leader.lastScannedBy})` : '');
      item.lastScannedAt = item.lastScannedAt || leader.lastScannedAt || '';
    }
  }

  function dedupeByReference(rows) {
    const seen = new Set();
    const out = [];
    for (const r of rows) {
      const key = String(r.reference || '').toUpperCase();
      if (seen.has(key)) continue;
      seen.add(key);
      out.push(r);
    }
    return out;
  }

  function statusSummary(rows) {
    if (!rows.length) {
      return {
        expected_refs: 0, expected_trolleys: 0, scanned_refs: 0, scanned_trolleys: 0, effective_scanned_trolleys: 0,
        pending_refs: 0, pending_trolleys: 0, extra_refs: 0,
        rfid_expected_trolleys: 0, rfid_effective_trolleys: 0,
        photo_expected_trolleys: 0, photo_effective_trolleys: 0,
        total_required_units: 0, total_completed_units: 0,
      };
    }
    const perRef = dedupeByReference(rows);
    // A reference needing neither RFID nor photo has nothing expected of it
    // at all -- it stays visible in the table (see item.status = 'not_required'
    // in buildStateForDate) but must not inflate/drag down the expected,
    // pending, or scanned totals below, since nothing is actually pending on it.
    const countedRefs = perRef.filter((r) => r.requiresRfid !== false || r.requiresPhoto !== false);
    const scannedRefs = countedRefs.filter(r => r.scannedCount >= r.trolleyCount);
    const pendingRefs = countedRefs.filter(r => r.scannedCount === 0);
    const pendingTrolleys = countedRefs.reduce((acc, r) => acc + Math.max(r.trolleyCount - r.scannedCount, 0), 0);
    const extraRefs = perRef.filter(r => String(r.status || '').toLowerCase() === 'extra');

    // Photo and RFID are independent checks -- some references need only one
    // of the two, or neither -- so each ring only counts references that
    // actually require that check, and "Total" is the combined completion
    // across both dimensions' required units (a reference needing both counts
    // toward the total twice; one needing only one counts once).
    const needsRfid = perRef.filter((r) => r.requiresRfid !== false);
    const needsPhoto = perRef.filter((r) => r.requiresPhoto !== false);
    const rfidExpected = needsRfid.reduce((a, r) => a + r.trolleyCount, 0);
    const rfidEffective = needsRfid.reduce((a, r) => a + Math.min(r.rfidCount || 0, r.trolleyCount), 0);
    const photoExpected = needsPhoto.reduce((a, r) => a + r.trolleyCount, 0);
    const photoEffective = needsPhoto.reduce((a, r) => a + Math.min(r.photoCount || 0, r.trolleyCount), 0);

    return {
      expected_refs: countedRefs.length,
      expected_trolleys: countedRefs.reduce((a, r) => a + r.trolleyCount, 0),
      scanned_refs: scannedRefs.length,
      scanned_trolleys: countedRefs.reduce((a, r) => a + r.scannedCount, 0),
      // Per-reference capped at its own trolleyCount, so extra scans on one
      // reference can never offset another reference that's still pending —
      // used for the completion percentage, not the raw "Scanned count" stat.
      effective_scanned_trolleys: countedRefs.reduce((a, r) => a + Math.min(r.scannedCount, r.trolleyCount), 0),
      pending_refs: pendingRefs.length,
      pending_trolleys: pendingTrolleys,
      extra_refs: extraRefs.length,
      rfid_expected_trolleys: rfidExpected,
      rfid_effective_trolleys: rfidEffective,
      photo_expected_trolleys: photoExpected,
      photo_effective_trolleys: photoEffective,
      total_required_units: rfidExpected + photoExpected,
      total_completed_units: rfidEffective + photoEffective,
    };
  }

  function filterState(rows, truck, group, status) {
    return rows.filter(r =>
      (truck === 'All' || (r.truck || '') === truck) &&
      (group === 'All' || (r.group || '') === group) &&
      (status === 'All' || (r.status || '') === status)
    );
  }

  function applyReferenceExclusions(rows, excludedSet) {
    if (!rows.length || !excludedSet || excludedSet.size === 0) return rows;
    return rows.filter(r => !excludedSet.has(String(r.reference || '').toUpperCase()));
  }

  function filterEventsToVisibleReferences(events, visibleRefs) {
    if (!events.length) return events;
    return events.filter(e => visibleRefs.has(String(e.reference || '').toUpperCase()));
  }

  function classifyCanceledScan(row) {
    const filtered = Number(row.filteredTagCount) || 0;
    const expected = Number(row.expectedCount) || 0;
    if (filtered <= 0) return 'no_tags';
    if (expected <= 0) return 'unknown_expected';
    if (filtered > expected) return 'too_many';
    if (filtered < expected) return 'missing';
    return 'count_matches';
  }

  function enrichScansWithState(events, stateRows) {
    if (!events.length || !stateRows.length) return events;
    const perRef = {};
    for (const r of stateRows) {
      const key = String(r.reference || '').toUpperCase();
      if (!key || perRef[key]) continue;
      perRef[key] = r;
    }
    return events.map(e => {
      const stateRow = perRef[String(e.reference || '').toUpperCase()];
      const truck = e.truck || (stateRow ? stateRow.truck : '') || '';
      const group = e.group || (stateRow ? stateRow.group : '') || '';
      const mainCarrier = e.mainCarrier || (stateRow ? stateRow.mainCarrier : '') || '';
      let locations = e.locations;
      const hasLocations = Array.isArray(locations) ? locations.length > 0 : !!locations;
      if (!hasLocations) locations = stateRow ? stateRow.location : '';
      let expectedCount = e.expectedCount;
      if (!expectedCount) expectedCount = (stateRow ? stateRow.trolleyCount : 0) || 0;
      return { ...e, truck, group, mainCarrier, locations, expectedCount };
    });
  }

  function formatHms(d) {
    return d.toLocaleTimeString([], { hour12: false });
  }

  function truckScanDurations(events) {
    const withTs = events.filter(e => e._localTs);
    const byTruck = {};
    for (const e of withTs) {
      const truck = e.truck || 'No truck';
      if (!byTruck[truck]) byTruck[truck] = [];
      byTruck[truck].push(e._localTs);
    }
    return Object.entries(byTruck).map(([truck, times]) => {
      const sorted = times.slice().sort((a, b) => a - b);
      const first = sorted[0], last = sorted[sorted.length - 1];
      return {
        truck,
        first_scan: formatHms(first),
        last_scan: formatHms(last),
        scan_events: times.length,
        load_minutes: Math.round(((last - first) / 60000) * 10) / 10
      };
    });
  }

  function scanTimeframe(events) {
    const counts = {};
    for (const e of events) {
      if (!e._localTs) continue;
      const hour = String(e._localTs.getHours()).padStart(2, '0') + ':00';
      const truck = e.truck || 'No truck';
      const key = hour + '|' + truck;
      counts[key] = (counts[key] || 0) + 1;
    }
    return Object.entries(counts).map(([key, scans]) => {
      const [hour, truck] = key.split('|');
      return { hour, truck, scans };
    });
  }

  function carrierScanDurations(events) {
    const withTs = events.filter(e => e._localTs);
    const byCarrier = {};
    for (const e of withTs) {
      const carrier = e.mainCarrier || 'No carrier';
      if (!byCarrier[carrier]) byCarrier[carrier] = [];
      byCarrier[carrier].push(e._localTs);
    }
    return Object.entries(byCarrier).map(([carrier, times]) => {
      const sorted = times.slice().sort((a, b) => a - b);
      const first = sorted[0], last = sorted[sorted.length - 1];
      return {
        carrier,
        first_scan: formatHms(first),
        last_scan: formatHms(last),
        scan_events: times.length,
        load_minutes: Math.round(((last - first) / 60000) * 10) / 10
      };
    });
  }

  function carrierTimeframe(events) {
    const counts = {};
    for (const e of events) {
      if (!e._localTs) continue;
      const hour = String(e._localTs.getHours()).padStart(2, '0') + ':00';
      const carrier = e.mainCarrier || 'No carrier';
      const key = hour + '|' + carrier;
      counts[key] = (counts[key] || 0) + 1;
    }
    return Object.entries(counts).map(([key, scans]) => {
      const [hour, carrier] = key.split('|');
      return { hour, carrier, scans };
    });
  }

  function collapseMissingReferenceEvents(events) {
    const missing = events.filter(e => e.type === 'scan_missing_reference');
    const others = events.filter(e => e.type !== 'scan_missing_reference');
    if (!missing.length) return events;

    const groups = {};
    for (const e of missing) {
      const key = [e.localDateStr || '', e.reference || '', e.scannerId || ''].join('|');
      (groups[key] = groups[key] || []).push(e);
    }
    const collapsed = Object.values(groups).map(list => {
      const sorted = list.slice().sort((a, b) => (a._localTs?.getTime() || 0) - (b._localTs?.getTime() || 0));
      return { ...sorted[0], repeatCount: list.length };
    });
    return others.concat(collapsed);
  }

  // The references behind each counter of statusSummary -- the same rules,
  // so a clicked counter lists exactly the references it counts.
  function statusSummaryRefs(rows) {
    const perRef = dedupeByReference(rows);
    const countedRefs = perRef.filter((r) => r.requiresRfid !== false || r.requiresPhoto !== false);
    const needsPhoto = perRef.filter((r) => r.requiresPhoto !== false);
    const needsRfid = perRef.filter((r) => r.requiresRfid !== false);
    const notDoneFirst = (count) => (a, b) => ((count(a) >= a.trolleyCount) - (count(b) >= b.trolleyCount)) || String(a.reference).localeCompare(String(b.reference));
    return {
      expected_refs: countedRefs,
      expected_trolleys: countedRefs,
      scanned_refs: countedRefs.filter(r => r.scannedCount >= r.trolleyCount),
      scanned_trolleys: countedRefs.filter(r => r.scannedCount > 0),
      pending_refs: countedRefs.filter(r => r.scannedCount === 0),
      pending_trolleys: countedRefs.filter(r => r.trolleyCount - r.scannedCount > 0),
      extra_refs: perRef.filter(r => String(r.status || '').toLowerCase() === 'extra'),
      photo: needsPhoto.slice().sort(notDoneFirst(r => r.photoCount || 0)),
      rfid: needsRfid.slice().sort(notDoneFirst(r => r.rfidCount || 0)),
    };
  }

  function uniqueSorted(values) {
    return Array.from(new Set(values.filter(v => v))).sort();
  }

  return {
    parseTimestamp, localDateStr, todayStr, prepareEvents, normalizeLocations,
    statusFromCounts, rowsFromReferenceMap, buildStateForDate, dedupeByReference,
    statusSummary, statusSummaryRefs, filterState, applyReferenceExclusions, filterEventsToVisibleReferences,
    classifyCanceledScan, enrichScansWithState, truckScanDurations, scanTimeframe,
    carrierScanDurations, carrierTimeframe,
    collapseMissingReferenceEvents, uniqueSorted, formatHms
  };
})();
