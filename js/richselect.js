// =====================================================================
// RichSelect — a custom dropdown widget
// =====================================================================
// Native <select> can't render two-line options or show a different label
// when collapsed. This shared popup does: each option shows its value (bold)
// with the description underneath; the collapsed trigger shows only the value.
// A search box filters; a Clear row empties the field.
//
//   RichSelect.open(anchorEl, options, currentValue, onPick)
//     options:  [{ value, title, description }]  (title shown; value stored)
//     onPick(value, option|null) — called with '' when Clear is chosen.
//
// One popup is reused for every cell (appended to <body>, position:fixed) so it
// never gets clipped by the scrollable table.
// =====================================================================

const RichSelect = (() => {
  let popup, listEl, searchEl, current = null, activeIdx = -1, filtered = [];

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function build() {
    if (popup) return;
    popup = document.createElement('div');
    popup.className = 'rs-popup';
    popup.hidden = true;
    popup.innerHTML =
      '<div class="rs-search"><input type="text" class="rs-search-input" placeholder="Search…" autocomplete="off"></div>' +
      '<div class="rs-list"></div>';
    document.body.appendChild(popup);
    searchEl = popup.querySelector('.rs-search-input');
    listEl = popup.querySelector('.rs-list');

    searchEl.addEventListener('input', () => { activeIdx = -1; renderList(searchEl.value); });
    searchEl.addEventListener('keydown', onKey);
    document.addEventListener('mousedown', e => {
      if (!popup.hidden && !popup.contains(e.target) && (!current || e.target !== current.anchor)) close();
    });
    // A scroll OUTSIDE the popup (page/table) would misalign the fixed popup, so
    // close it — but ignore scrolling within the popup's own list.
    window.addEventListener('scroll', e => {
      if (!popup.hidden && !popup.contains(e.target)) close();
    }, true);
    window.addEventListener('resize', () => { if (!popup.hidden) close(); });
  }

  function open(anchor, options, value, onPick) {
    build();
    current = { anchor, options: options || [], value, onPick };
    activeIdx = -1;
    searchEl.value = '';
    renderList('');
    position(anchor);
    popup.hidden = false;
    searchEl.focus();
  }

  function close() {
    if (popup) popup.hidden = true;
    current = null;
  }

  function position(anchor) {
    const r = anchor.getBoundingClientRect();
    const width = Math.max(r.width, 240);
    popup.style.width = width + 'px';
    // Reveal off-screen briefly to measure height, then place.
    popup.style.visibility = 'hidden';
    popup.hidden = false;
    const ph = popup.offsetHeight;
    popup.hidden = true;
    popup.style.visibility = '';
    let top = r.bottom + 2;
    if (top + ph > window.innerHeight - 8 && r.top - ph > 8) top = r.top - ph - 2;
    let left = r.left;
    if (left + width > window.innerWidth - 8) left = window.innerWidth - 8 - width;
    popup.style.top = Math.max(8, top) + 'px';
    popup.style.left = Math.max(8, left) + 'px';
  }

  function renderList(filter) {
    const q = (filter || '').trim().toLowerCase();
    filtered = current.options.filter(o =>
      !q || String(o.title || o.value).toLowerCase().includes(q) || String(o.description || '').toLowerCase().includes(q)
    );
    const rows = filtered.map((o, i) => {
      const sel = o.value === current.value;
      return `<div class="rs-row${sel ? ' rs-row--selected' : ''}" data-i="${i}">
        <div class="rs-row__main">
          <div class="rs-row__value">${esc(o.title || o.value)}</div>
          ${o.description ? `<div class="rs-row__desc">${esc(o.description)}</div>` : ''}
        </div>
        ${sel ? '<span class="rs-check">✓</span>' : ''}
      </div>`;
    }).join('');
    listEl.innerHTML = (rows || '<div class="rs-empty">No matches</div>') +
      '<div class="rs-row rs-clear" data-clear="1">Clear</div>';

    listEl.querySelectorAll('.rs-row').forEach(el => {
      el.addEventListener('mousedown', ev => ev.preventDefault()); // keep search focus
      el.addEventListener('click', () => {
        if (el.dataset.clear) return pick('', null);
        const o = filtered[+el.dataset.i];
        pick(o.value, o);
      });
    });
  }

  function pick(value, opt) {
    const cb = current && current.onPick;
    close();
    if (cb) cb(value, opt);
  }

  function onKey(e) {
    const rows = Array.from(listEl.querySelectorAll('.rs-row'));
    if (e.key === 'ArrowDown') { e.preventDefault(); activeIdx = Math.min(activeIdx + 1, rows.length - 1); paint(rows); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); activeIdx = Math.max(activeIdx - 1, 0); paint(rows); }
    else if (e.key === 'Enter') { e.preventDefault(); if (rows[activeIdx]) rows[activeIdx].click(); }
    else if (e.key === 'Escape') { e.preventDefault(); close(); }
  }

  function paint(rows) {
    rows.forEach((r, i) => r.classList.toggle('rs-row--active', i === activeIdx));
    if (rows[activeIdx]) rows[activeIdx].scrollIntoView({ block: 'nearest' });
  }

  return { open, close };
})();
