// =====================================================================
// Editable TIDP grid (replaces the Excel round-trip)
// =====================================================================
// Renders the TIDP rows as an editable table. Each edit mutates the row object
// in place and fires onChange(row) so app.js can mark the cache dirty and
// schedule a save. Dropdown options come from setMetadata(); uploaded rows are
// locked (they already exist in ACC — delete to recreate).
// =====================================================================

const Grid = (() => {
  let tbody = null;
  let thead = null;
  let rows = [];
  let meta = {
    namingFields: [],   // [{ name, options:[{value,description}], freeText }] from the project
    templates: [],
    statusOptions: [],
    docClassificationOptions: [],
    extraFields: [],    // opt-in ACC custom-attribute columns (TIDP_Extra_Columns)
  };
  let onChange = () => {};
  let onStructureChange = () => {};
  let activeRowId = null; // last row the user focused — heading inserts above this

  function newId() { return 'r-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6); }

  function newRow() {
    return {
      id: newId(),
      titleLine: '', fileDescription: '', status: '', documentClassification: '',
      templateUrn: '', templateName: '',
      iia: {},    // Information Identification values keyed by naming-standard field name
      extra: {},  // opt-in custom-attribute values keyed by ACC attribute name
      targetFolderUrn: '', targetFolderName: '',
      uploaded: false, accFileUrn: null, uploadedAt: null, uploadError: null,
    };
  }

  // A section heading row — visible in the table to group docs, but skipped on
  // upload/validation/numbering (never goes to Forma).
  function newHeading(label) {
    return { id: newId(), type: 'heading', label: label || '' };
  }
  function isHeading(row) { return row && row.type === 'heading'; }

  function init(opts) {
    tbody = opts.tbody;
    thead = opts.thead || null;
    onChange = opts.onChange || onChange;
    onStructureChange = opts.onStructureChange || onStructureChange;
    tbody.addEventListener('change', handleEdit);
    tbody.addEventListener('input', handleEdit);
    tbody.addEventListener('click', handleClick);
    tbody.addEventListener('focusin', handleFocusIn);
    tbody.addEventListener('dragstart', handleDragStart);
    tbody.addEventListener('dragover', handleDragOver);
    tbody.addEventListener('drop', handleDrop);
    tbody.addEventListener('dragend', handleDragEnd);
  }

  function setRows(r) { rows = r; }
  function getRows() { return rows; }
  function setMetadata(m) { meta = { ...meta, ...m }; renderHeader(); }

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function textHtml(field, current, disabled) {
    return `<input type="text" data-field="${field}" value="${escapeHtml(current)}"${disabled ? ' disabled' : ''}>`;
  }

  // Custom dropdown trigger — shows only the selected value (a dash when empty).
  // The rich popup (RichSelect) renders value + description per option.
  function cellSelectHtml(field, display, disabled) {
    const empty = !display;
    return `<button type="button" class="cell-select${empty ? ' cell-select--empty' : ''}" data-field="${field}"${disabled ? ' disabled' : ''}>${escapeHtml(display || '—')}</button>`;
  }

  // A naming-standard (Information Identification) field uses the key "iia:<name>";
  // an opt-in custom-attribute column uses "extra:<name>".
  function iiaName(field) { return field.indexOf('iia:') === 0 ? field.slice(4) : null; }
  function extraName(field) { return field.indexOf('extra:') === 0 ? field.slice(6) : null; }

  // Extra columns that actually resolved to an ACC attribute — the only ones rendered.
  function usableExtras() { return (meta.extraFields || []).filter(f => !f.unavailable); }

  // Option set for a dropdown field as [{ value, title, description }]:
  // title is shown (top line + collapsed display), value is stored on the row.
  function optionsForField(field) {
    if (field === 'status') {
      return (meta.statusOptions || []).map(o => ({ value: o.value, title: o.value, description: o.description }));
    }
    if (field === 'documentClassification') {
      return (meta.docClassificationOptions || []).map(o => ({ value: o.value, title: o.value, description: o.description }));
    }
    if (field === 'templateUrn') {
      return (meta.templates || []).map(t => ({ value: t.templateID, title: t.templateName, description: '' }));
    }
    const name = iiaName(field);
    if (name) {
      const f = (meta.namingFields || []).find(x => x.name === name);
      return f ? f.options.map(o => ({ value: o.value, title: o.value, description: o.description })) : [];
    }
    const xname = extraName(field);
    if (xname) {
      const f = usableExtras().find(x => x.name === xname);
      return f ? f.options.map(o => ({ value: o.value, title: o.value, description: o.description })) : [];
    }
    return [];
  }

  function valueForField(field, row) {
    const name = iiaName(field);
    if (name) return (row.iia && row.iia[name]) || '';
    const xname = extraName(field);
    if (xname) return (row.extra && row.extra[xname]) || '';
    return row[field] || '';
  }

  // What the collapsed trigger shows: template name for the template field,
  // otherwise the stored value itself.
  function displayForField(field, row) {
    if (field === 'templateUrn') return row.templateName || '';
    return valueForField(field, row);
  }

  function statusBadge(row) {
    if (row.uploaded) return '<span class="badge badge--ok" title="' + escapeHtml(row.uploadedAt || '') + '">Uploaded</span>';
    if (row.uploadSkipped) return '<span class="badge badge--skip" title="' + escapeHtml(row.uploadError || '') + '">Exists</span>';
    if (row.uploadError) return '<span class="badge badge--err" title="' + escapeHtml(row.uploadError) + '">Failed</span>';
    return '<span class="badge badge--pending">Not uploaded</span>';
  }

  // Fixed left + (opt-in extra columns) + (dynamic naming columns) + derived/status/actions.
  // Extras sit with the other descriptive columns, keeping the naming (IIA) fields
  // together at the right-hand end where they read as the file name.
  const FIXED_LEFT = ['#', 'Title Line', 'File Description', 'Status', 'Doc Classification', 'Template'];
  function totalCols() {
    return FIXED_LEFT.length + usableExtras().length + (meta.namingFields || []).length + 3;
  } // + File name, Upload, actions

  function renderHeader() {
    if (!thead) thead = document.getElementById('tidpTableHead');
    if (!thead) return;
    const cols = FIXED_LEFT
      .concat(usableExtras().map(f => f.name))
      .concat((meta.namingFields || []).map(f => f.name))
      .concat(['File name', 'Upload', '']);
    thead.innerHTML = '<tr>' + cols.map(c => `<th>${escapeHtml(c)}</th>`).join('') + '</tr>';
  }

  function headingHtml(row) {
    return `<tr data-row-id="${row.id}" class="heading-row">
      <td class="col-num drag-handle" draggable="true" title="Drag to reorder">⋮⋮</td>
      <td class="heading-cell" colspan="${totalCols() - 2}"><input type="text" class="heading-input" data-field="__heading" value="${escapeHtml(row.label || '')}" placeholder="Section heading…"></td>
      <td class="col-actions"><button type="button" class="row-del" data-action="delete" title="Delete heading">&times;</button></td>
    </tr>`;
  }

  function rowHtml(row, num) {
    const d = row.uploaded || row.uploadSkipped; // lock uploaded + already-exists rows
    // Dynamic Information Identification cells, one per naming-standard field.
    const iiaCells = (meta.namingFields || []).map(f => {
      const field = 'iia:' + f.name;
      const val = (row.iia && row.iia[f.name]) || '';
      return f.freeText
        ? `<td>${textHtml(field, val, d)}</td>`
        : `<td>${cellSelectHtml(field, val, d)}</td>`;
    }).join('');

    // Opt-in custom-attribute cells: dropdown when ACC defines a value list, else free text.
    const extraCells = usableExtras().map(f => {
      const field = 'extra:' + f.name;
      const val = (row.extra && row.extra[f.name]) || '';
      return f.freeText
        ? `<td>${textHtml(field, val, d)}</td>`
        : `<td>${cellSelectHtml(field, val, d)}</td>`;
    }).join('');

    return `<tr data-row-id="${row.id}" class="${d ? 'row--locked' : ''}">
      <td class="col-num drag-handle" draggable="true" title="Drag to reorder">${num}</td>
      <td>${textHtml('titleLine', row.titleLine, d)}</td>
      <td>${textHtml('fileDescription', row.fileDescription, d)}</td>
      <td>${cellSelectHtml('status', displayForField('status', row), d)}</td>
      <td>${cellSelectHtml('documentClassification', displayForField('documentClassification', row), d)}</td>
      <td>${cellSelectHtml('templateUrn', displayForField('templateUrn', row), d)}</td>
      ${extraCells}
      ${iiaCells}
      <td class="col-filename"><code>${escapeHtml(buildFileName(row))}</code></td>
      <td class="col-status">${statusBadge(row)}</td>
      <td class="col-actions"><button type="button" class="row-del" data-action="delete" title="Delete row">&times;</button></td>
    </tr>`;
  }

  function render() {
    if (!tbody) return;
    renderHeader();
    if (!rows.length) {
      tbody.innerHTML = `<tr class="empty-row"><td colspan="${totalCols()}">No TIDP rows yet — click “Add row” to start.</td></tr>`;
      return;
    }
    let n = 0; // document rows are numbered; heading rows are not
    tbody.innerHTML = rows.map(r => isHeading(r) ? headingHtml(r) : rowHtml(r, ++n)).join('');
    if (activeRowId) {
      const tr = tbody.querySelector(`tr[data-row-id="${activeRowId}"]`);
      if (tr) tr.classList.add('row-active');
    }
  }

  function handleFocusIn(e) {
    const tr = e.target.closest && e.target.closest('tr[data-row-id]');
    if (!tr || tr.dataset.rowId === activeRowId) return;
    activeRowId = tr.dataset.rowId;
    tbody.querySelectorAll('.row-active').forEach(el => el.classList.remove('row-active'));
    tr.classList.add('row-active');
  }

  // Re-render only the derived cells (filename) for one row without rebuilding it,
  // so the user's focus/caret in the edited input is preserved.
  function refreshDerived(tr, row) {
    const fn = tr.querySelector('.col-filename code');
    if (fn) fn.textContent = buildFileName(row);
  }

  function rowFromEvent(e) {
    const tr = e.target.closest('tr[data-row-id]');
    if (!tr) return {};
    const row = rows.find(r => r.id === tr.dataset.rowId);
    return { tr, row };
  }

  function handleEdit(e) {
    const field = e.target.dataset && e.target.dataset.field;
    if (!field) return;
    const { tr, row } = rowFromEvent(e);
    if (!row) return;

    if (field === '__heading') {
      row.label = e.target.value;
      onChange(row);
      return;
    }
    const name = iiaName(field);
    if (name) {
      if (!row.iia) row.iia = {};
      let val = e.target.value;
      // On blur (change), zero-pad a NUMERIC field to its minLength so the cell
      // matches the file name (e.g. "1" -> "0001"). Not on every keystroke.
      if (e.type === 'change') {
        const f = (meta.namingFields || []).find(x => x.name === name);
        const t = String(val).trim();
        if (f && f.numeric && f.minLength && /^\d+$/.test(t)) {
          val = t.padStart(f.minLength, '0');
          e.target.value = val;
        }
      }
      row.iia[name] = val;
      refreshDerived(tr, row);
      onChange(row);
      return;
    }
    const xname = extraName(field);
    if (xname) {
      if (!row.extra) row.extra = {};
      row.extra[xname] = e.target.value;
    } else {
      row[field] = e.target.value;
    }
    onChange(row);
  }

  function handleClick(e) {
    // Open the rich dropdown when a custom-select trigger is clicked.
    const btn = e.target.closest('.cell-select');
    if (btn && !btn.disabled) {
      const { tr, row } = rowFromEvent(e);
      if (!row) return;
      const field = btn.dataset.field;
      RichSelect.open(btn, optionsForField(field), valueForField(field, row), (value, opt) => {
        const name = iiaName(field);
        const xname = extraName(field);
        if (name) {
          if (!row.iia) row.iia = {};
          row.iia[name] = value;
          refreshDerived(tr, row);
        } else if (xname) {
          if (!row.extra) row.extra = {};
          row.extra[xname] = value;
        } else {
          row[field] = value;
          if (field === 'templateUrn') row.templateName = opt ? opt.title : '';
        }
        btn.textContent = displayForField(field, row) || '—';
        btn.classList.toggle('cell-select--empty', !value);
        onChange(row);
      });
      return;
    }

    const action = e.target.dataset && e.target.dataset.action;
    if (action !== 'delete') return;
    const { row } = rowFromEvent(e);
    if (!row) return;
    if (row.uploaded && !confirm('This row is already uploaded to ACC. Deleting it here only removes it from the register, not from ACC. Continue?')) {
      return;
    }
    const i = rows.findIndex(r => r.id === row.id);
    if (i >= 0) rows.splice(i, 1);
    render();
    onStructureChange();
  }

  function addRow(defaults) {
    rows.push({ ...newRow(), ...(defaults || {}) });
    render();
    onStructureChange();
  }

  // Insert a heading above the active (last-focused) row, or at the end if none.
  function addHeading() {
    const h = newHeading('');
    const idx = activeRowId ? rows.findIndex(r => r.id === activeRowId) : -1;
    if (idx >= 0) rows.splice(idx, 0, h);
    else rows.push(h);
    render();
    onStructureChange();
    const el = tbody.querySelector(`tr[data-row-id="${h.id}"] .heading-input`);
    if (el) el.focus();
  }

  // ---- drag-to-reorder ----
  let dragId = null;

  function clearDropMarkers() {
    tbody.querySelectorAll('.drop-before, .drop-after').forEach(el => el.classList.remove('drop-before', 'drop-after'));
  }

  function handleDragStart(e) {
    const handle = e.target.closest && e.target.closest('.drag-handle');
    const tr = e.target.closest && e.target.closest('tr[data-row-id]');
    if (!handle || !tr) { if (e.preventDefault) e.preventDefault(); return; }
    dragId = tr.dataset.rowId;
    if (e.dataTransfer) { e.dataTransfer.effectAllowed = 'move'; try { e.dataTransfer.setData('text/plain', dragId); } catch (_) {} }
    tr.classList.add('row-dragging');
  }

  function handleDragOver(e) {
    if (!dragId) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
    const tr = e.target.closest && e.target.closest('tr[data-row-id]');
    clearDropMarkers();
    if (!tr || tr.dataset.rowId === dragId) return;
    const rect = tr.getBoundingClientRect();
    tr.classList.add((e.clientY - rect.top) > rect.height / 2 ? 'drop-after' : 'drop-before');
  }

  function handleDrop(e) {
    if (!dragId) return;
    e.preventDefault();
    const tr = e.target.closest && e.target.closest('tr[data-row-id]');
    if (tr && tr.dataset.rowId !== dragId) {
      const rect = tr.getBoundingClientRect();
      moveRow(dragId, tr.dataset.rowId, (e.clientY - rect.top) > rect.height / 2);
    }
    cleanupDrag();
  }

  function handleDragEnd() { cleanupDrag(); }

  function cleanupDrag() {
    clearDropMarkers();
    const d = tbody.querySelector('.row-dragging');
    if (d) d.classList.remove('row-dragging');
    dragId = null;
  }

  function moveRow(fromId, toId, after) {
    const from = rows.findIndex(r => r.id === fromId);
    if (from < 0) return;
    const [moved] = rows.splice(from, 1);
    let to = rows.findIndex(r => r.id === toId);
    if (to < 0) rows.push(moved);
    else rows.splice(after ? to + 1 : to, 0, moved);
    render();
    onStructureChange();
  }

  // Every naming-standard field, Title Line and Template are blocking;
  // Status / Document Classification / File Description warn (placeholder defaults).
  // Heading rows are skipped (they never go to Forma).
  function validate() {
    const errors = [];
    const warnings = [];
    let n = 0;
    rows.forEach(row => {
      if (isHeading(row)) return;
      n++;
      (meta.namingFields || []).forEach(f => {
        if (!String((row.iia && row.iia[f.name]) || '').trim()) errors.push(`Row ${n}: "${f.name}" is required.`);
      });
      if (!String(row.titleLine || '').trim()) errors.push(`Row ${n}: "Title Line" is required.`);
      if (!row.templateUrn) errors.push(`Row ${n}: "Placeholder Template" is required.`);
      ['status', 'documentClassification', 'fileDescription'].forEach(f => {
        if (!String(row[f] || '').trim()) warnings.push(`Row ${n}: "${f}" is empty — a placeholder default will be used.`);
      });
    });
    return { errors, warnings };
  }

  return { init, setRows, getRows, setMetadata, render, addRow, addHeading, validate, newRow, newHeading };
})();
