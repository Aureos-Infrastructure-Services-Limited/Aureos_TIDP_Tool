// =====================================================================
// Import existing Excel TIDPs (old tool's V1 + V2 templates)
// =====================================================================
// Reads the "TIDP" sheet of an uploaded .xlsx and maps it to grid rows. Handles
// BOTH old templates:
//   - V2: header on the first row (Title Line, File Description, Status,
//     Document Classification, Placeholder Template, …, IIA columns).
//   - V1: a metadata block at the top with the data-table header further down
//     (Item, Description / Title, Stage, …, Placeholder Template, IIA columns);
//     no Status / Document Classification columns.
// The header row is auto-detected (the row containing "Placeholder Template" /
// "Project PIN" / "Information identification"). The IIA component columns share
// the same labels in both templates, so they're matched by those labels and
// mapped to the project's naming-standard fields by order. Placeholder Template
// is matched by name to THIS project's templates. Target Folder is ignored
// (locked to the company WIP folder in v2). Uses SheetJS (XLSX), CDN-loaded.
//
// Field mapping decisions (per Aureos):
//   - V1 "Description / Title" -> BOTH Title Line and File Description.
//   - V1 has no Status -> default to the project's S0 option; Doc Classification blank.
// =====================================================================

const TidpImport = (() => {
  // IIA component labels — identical in V1 and V2 — in canonical order. Mapped
  // positionally to the project's naming-standard fields.
  const IIA_LABELS = ['Project PIN', 'Originator', 'Functional Breakdown', 'Spatial Breakdown', 'Form', 'Discipline', 'Number'];
  // Anchors that identify the data-table header row.
  const HEADER_ANCHORS = ['placeholder template', 'project pin', 'information identification (automatic)'];

  // Accept the cell value as-is, or — if it looks like "CODE - Description" —
  // the leading code, whichever matches a naming-field option. Free-text fields
  // (no options, e.g. Number) are taken verbatim.
  function resolveOptionValue(field, raw) {
    const v = String(raw == null ? '' : raw).trim();
    if (!v || !field.options || !field.options.length) return v;
    if (field.options.some(o => o.value === v)) return v;
    const head = v.split(/\s+[-—]\s+/)[0].trim();
    if (field.options.some(o => o.value === head)) return head;
    return v;
  }

  // Find the header row by scanning the first ~40 rows for a known anchor.
  function findHeaderRow(aoa) {
    for (let r = 0; r < Math.min(aoa.length, 40); r++) {
      const lc = (aoa[r] || []).map(c => String(c).trim().toLowerCase());
      if (HEADER_ANCHORS.some(a => lc.includes(a))) return r;
    }
    return 0;
  }

  async function parse(file, meta) {
    if (typeof XLSX === 'undefined') throw new Error('Spreadsheet library (XLSX) failed to load.');
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const sheetName = wb.SheetNames.find(n => n.toLowerCase() === 'tidp');
    if (!sheetName) throw new Error('No "TIDP" sheet found in this workbook.');
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '', blankrows: false });
    if (!aoa.length) return { rows: [], imported: 0, skipped: 0, warnings: ['The TIDP sheet is empty.'] };

    const hr = findHeaderRow(aoa);
    const headers = (aoa[hr] || []).map(h => String(h).trim());
    const lc = headers.map(h => h.toLowerCase());
    const col = name => lc.indexOf(name.toLowerCase());

    // Descriptive columns. V2 has Title Line / File Description; V1 has a single
    // "Description / Title" used for both.
    const cTitle = col('Title Line') >= 0 ? col('Title Line') : col('Description / Title');
    const cDesc = col('File Description') >= 0 ? col('File Description') : col('Description / Title');
    const cStatus = col('Status');                       // -1 in V1
    const cDocClass = col('Document Classification');    // -1 in V1
    const cTmpl = col('Placeholder Template');
    const cItem = col('Item');                           // V1 only — heading rows have it blank
    const cStage = col('Stage');                         // V1 only

    // IIA columns by their shared labels, mapped to naming fields by order.
    const fields = Naming.fields || [];
    const iiaCols = IIA_LABELS.map(l => col(l)); // -1 where absent
    const warnings = [];
    const matched = iiaCols.filter(i => i >= 0).length;
    if (matched < fields.length) {
      warnings.push(`Matched ${matched} of ${fields.length} identification column(s) by label — check the imported codes.`);
    }

    // Default Status for V1 (no Status column): the project's S0 option.
    const s0opt = ((meta && meta.statusOptions) || []).find(o => String(o.value).trim().toUpperCase().startsWith('S0'));
    const s0Value = s0opt ? s0opt.value : 'S0';

    const out = [];
    let skipped = 0;
    for (let r = hr + 1; r < aoa.length; r++) {
      const cells = aoa[r] || [];
      const get = i => (i >= 0 && i < cells.length) ? String(cells[i]).trim() : '';

      const iia = {};
      let anyIia = false;
      fields.forEach((f, p) => {
        const ci = iiaCols[p];
        let v = ci >= 0 ? resolveOptionValue(f, get(ci)) : '';
        // Zero-pad NUMERIC fields to the standard's minLength (e.g. "1" -> "0001").
        if (f.numeric && f.minLength && /^\d+$/.test(v)) v = v.padStart(f.minLength, '0');
        iia[f.name] = v;
        if (v) anyIia = true;
      });
      const title = get(cTitle);
      if (!anyIia && !title) { skipped++; continue; } // blank / spacer row

      const tname = get(cTmpl);

      // Section heading row: a title with no document data around it (no IIA, no
      // template, and — in V1 — no Item/Stage). Best-effort per the agreed behaviour.
      if (title && !anyIia && !tname && !get(cItem) && !get(cStage)) {
        out.push({ type: 'heading', label: title });
        continue;
      }
      let templateUrn = '', templateName = tname;
      if (tname && meta && meta.templates) {
        const t = meta.templates.find(t => t.templateName.toLowerCase() === tname.toLowerCase());
        if (t) { templateUrn = t.templateID; templateName = t.templateName; }
        else warnings.push(`Row ${r + 1}: template "${tname}" isn't in this project — set it manually.`);
      }

      out.push({
        titleLine: title,
        fileDescription: get(cDesc),
        status: cStatus >= 0 ? get(cStatus) : s0Value,
        documentClassification: cDocClass >= 0 ? get(cDocClass) : '',
        templateUrn, templateName,
        iia,
      });
    }

    return { rows: out, imported: out.length, skipped, warnings };
  }

  return { parse };
})();
