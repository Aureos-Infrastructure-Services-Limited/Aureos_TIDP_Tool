// =====================================================================
// Conflict resolution modal
// =====================================================================
// Shown when BOTH the local cached draft and the SharePoint copy changed since
// they were last in sync. Presents a per-row diff and lets the user choose which
// version of each differing row to keep, then returns the merged TIDP data.
//
//   ConflictModal.resolve(localData, serverData) -> Promise<mergedData | null>
//     resolves to the merged data object, or null if the user cancelled.
// =====================================================================

const ConflictModal = (() => {
  function byId(rows) {
    const map = new Map();
    (rows || []).forEach(r => { if (r && r.id) map.set(r.id, r); });
    return map;
  }

  // Deep, key-order-independent stringify so nested objects (e.g. row.iia) are
  // compared correctly. A flat key-array replacer would not recurse into them.
  function stableStringify(o) {
    if (o === null || typeof o !== 'object') return JSON.stringify(o);
    if (Array.isArray(o)) return '[' + o.map(stableStringify).join(',') + ']';
    return '{' + Object.keys(o).sort().map(k => JSON.stringify(k) + ':' + stableStringify(o[k])).join(',') + '}';
  }

  // Stable comparison of two rows (ignores nothing — upload tracking matters).
  function sameRow(a, b) {
    return stableStringify(a) === stableStringify(b);
  }

  function fileName(row) {
    try { return buildFileName(row); } catch { return row.id; }
  }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  // Build the diff entries between local and server rows.
  function diff(localData, serverData) {
    const L = byId(localData.rows);
    const S = byId(serverData.rows);
    const ids = new Set([...L.keys(), ...S.keys()]);
    const entries = [];
    ids.forEach(id => {
      const l = L.get(id);
      const s = S.get(id);
      if (l && s) {
        if (!sameRow(l, s)) entries.push({ id, type: 'changed', local: l, server: s });
      } else if (l && !s) {
        entries.push({ id, type: 'localOnly', local: l });
      } else if (!l && s) {
        entries.push({ id, type: 'serverOnly', server: s });
      }
    });
    return entries;
  }

  function entryHtml(e, idx) {
    if (e.type === 'changed') {
      return `<div class="cf-entry">
        <div class="cf-entry__title">Row differs: <code>${esc(fileName(e.local))}</code></div>
        <label><input type="radio" name="cf-${idx}" value="local" checked> Keep my version</label>
        <label><input type="radio" name="cf-${idx}" value="server"> Keep server version</label>
      </div>`;
    }
    if (e.type === 'localOnly') {
      return `<div class="cf-entry">
        <div class="cf-entry__title">Only in your version: <code>${esc(fileName(e.local))}</code></div>
        <label><input type="radio" name="cf-${idx}" value="keep" checked> Keep it</label>
        <label><input type="radio" name="cf-${idx}" value="drop"> Drop it</label>
      </div>`;
    }
    return `<div class="cf-entry">
      <div class="cf-entry__title">Only on server: <code>${esc(fileName(e.server))}</code></div>
      <label><input type="radio" name="cf-${idx}" value="keep" checked> Keep it</label>
      <label><input type="radio" name="cf-${idx}" value="drop"> Drop it</label>
    </div>`;
  }

  function resolve(localData, serverData) {
    return new Promise(resolvePromise => {
      const entries = diff(localData, serverData);

      // No row-level differences (e.g. only metadata changed) — keep local rows.
      if (entries.length === 0) {
        resolvePromise({ ...serverData, rows: localData.rows, updatedAt: new Date().toISOString() });
        return;
      }

      const overlay = document.createElement('div');
      overlay.className = 'cf-overlay';
      overlay.innerHTML = `
        <div class="cf-panel" role="dialog" aria-modal="true">
          <h2>Resolve sync conflict</h2>
          <p>This TIDP changed both here and in SharePoint since you last synced.
             Choose which version of each differing row to keep.</p>
          <div class="cf-quick">
            <button type="button" data-quick="local">Keep all mine</button>
            <button type="button" data-quick="server">Take all server</button>
          </div>
          <div class="cf-entries">${entries.map(entryHtml).join('')}</div>
          <div class="cf-actions">
            <button type="button" class="cf-cancel">Cancel</button>
            <button type="button" class="cf-apply">Apply &amp; save</button>
          </div>
        </div>`;
      document.body.appendChild(overlay);

      const close = result => { overlay.remove(); resolvePromise(result); };

      overlay.querySelectorAll('[data-quick]').forEach(btn => {
        btn.addEventListener('click', () => {
          const which = btn.dataset.quick;
          entries.forEach((e, idx) => {
            const val = e.type === 'changed'
              ? which
              : (e.type === 'localOnly' ? (which === 'local' ? 'keep' : 'drop')
                                        : (which === 'server' ? 'keep' : 'drop'));
            const input = overlay.querySelector(`input[name="cf-${idx}"][value="${val}"]`);
            if (input) input.checked = true;
          });
        });
      });

      overlay.querySelector('.cf-cancel').addEventListener('click', () => close(null));
      overlay.querySelector('.cf-apply').addEventListener('click', () => {
        const Lmap = byId(localData.rows);
        const Smap = byId(serverData.rows);
        // Start from rows that are identical on both sides.
        const merged = [];
        const handled = new Set();
        entries.forEach((e, idx) => {
          handled.add(e.id);
          const choice = overlay.querySelector(`input[name="cf-${idx}"]:checked`).value;
          if (e.type === 'changed') merged.push(choice === 'server' ? e.server : e.local);
          else if (e.type === 'localOnly' && choice === 'keep') merged.push(e.local);
          else if (e.type === 'serverOnly' && choice === 'keep') merged.push(e.server);
        });
        // Add the unchanged-on-both rows (present + identical in both maps).
        Lmap.forEach((row, id) => {
          if (!handled.has(id) && Smap.has(id)) merged.push(row);
        });
        close({ ...serverData, rows: merged, updatedAt: new Date().toISOString() });
      });
    });
  }

  return { resolve };
})();
