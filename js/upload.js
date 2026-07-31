// =====================================================================
// ACC upload — create placeholder items + set custom attributes
// =====================================================================
// Ported from ACC_TIDP_File_Uploader (postNewCopyOfItem + postCustomItemDetails),
// adapted to operate on in-memory grid rows and to track upload status PER ROW.
// Only rows with uploaded !== true are pushed, so a re-run never double-creates.
// After each row, onRowDone(row) is called so app.js can persist progress (a
// crash mid-upload then leaves already-uploaded rows correctly flagged).
// =====================================================================

const Upload = (() => {
  function valueOrFallback(value, fallback) {
    if (value === undefined || value === null) return fallback;
    const s = String(value).trim();
    return s === '' ? fallback : s;
  }

  function findByName(name, defs) {
    return (defs || []).find(o => o && o.name === name);
  }

  // Create a new item as a copy of the template, into the target folder.
  async function postNewCopyOfItem(token, projectId, fileName, targetFolderUrn, templateUrn) {
    const body = {
      jsonapi: { version: '1.0' },
      data: {
        type: 'items',
        relationships: {
          tip: { data: { type: 'versions', id: '1' } },
          parent: { data: { type: 'folders', id: targetFolderUrn } },
        },
      },
      included: [{ type: 'versions', id: '1', attributes: { name: fileName } }],
    };
    const resp = await fetch(
      `https://developer.api.autodesk.com/data/v1/projects/b.${projectId}/items?copyFrom=${templateUrn}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/vnd.api+json', Authorization: 'Bearer ' + token },
        body: JSON.stringify(body),
      }
    );
    return resp.json();
  }

  // Batch-update the doc custom attributes on the new version.
  async function postCustomItemDetails(token, projectId, versionUrn, fields, defs, defaults) {
    const titleLine = valueOrFallback(fields.titleLine, fields.fileName);
    const fileDescription = valueOrFallback(fields.fileDescription, 'TIDP Placeholder File');
    const status = valueOrFallback(fields.status, defaults.status);
    const docClassification = valueOrFallback(fields.documentClassification, defaults.docClassification);

    const titleId = findByName('Title Line 1', defs);
    const revId = findByName('Revision', defs);
    const descId = findByName('File Description', defs);
    const statusId = findByName('Status', defs);
    const docId = findByName('Document Classification', defs);

    const payload = [];
    if (titleId) payload.push({ id: titleId.id, value: titleLine });
    if (revId) payload.push({ id: revId.id, value: CONFIG.tidp.revisionDefault });
    if (descId) payload.push({ id: descId.id, value: fileDescription });
    if (statusId && status) payload.push({ id: statusId.id, value: status });
    if (docId && docClassification) payload.push({ id: docId.id, value: docClassification });

    // Opt-in extra columns (TIDP_Extra_Columns). Resolved by name against THIS
    // folder's definitions, so the id is always right for the folder being written
    // to — even if the grid's column set came from a different folder. Empty values
    // are skipped rather than blanking the attribute.
    Object.entries(fields.extra || {}).forEach(([name, value]) => {
      const v = String(value == null ? '' : value).trim();
      if (!v) return;
      const def = findByName(name, defs);
      if (def) payload.push({ id: def.id, value: v });
    });

    const resp = await fetch(
      `https://developer.api.autodesk.com/bim360/docs/v1/projects/${projectId}/versions/${versionUrn}/custom-attributes:batch-update`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + token },
        body: JSON.stringify(payload),
      }
    );
    return resp.json();
  }

  // Lazily fetch + cache the custom-attribute defs (and list defaults) per folder.
  async function getFolderDefs(cacheMap, readToken, projectId, folderId) {
    if (cacheMap.has(folderId)) return cacheMap.get(folderId);
    const defs = await getItemCustomDetails(readToken, projectId, folderId);
    const statusVals = extractAttributeValues(findByName('Status', defs));
    const docVals = extractAttributeValues(findByName('Document Classification', defs));
    const entry = {
      defs,
      defaults: { status: statusVals[0] || '', docClassification: docVals[0] || '' },
    };
    cacheMap.set(folderId, entry);
    return entry;
  }

  async function uploadOne(row, projectId, tokens, defsCache, log) {
    const fileName = buildFileName(row);
    const { defs, defaults } = await getFolderDefs(defsCache, tokens.read, projectId, row.targetFolderUrn);

    const created = await postNewCopyOfItem(
      tokens.create, projectId, fileName, row.targetFolderUrn, row.templateUrn
    );
    if (!created) throw new Error('No response from create-item request (network error?)');
    if (created.errors) throw new Error('Create-item API error: ' + JSON.stringify(created.errors));
    if (!created.included || !created.included[0] || !created.included[0].id) {
      throw new Error('Create-item response missing included[0].id: ' + JSON.stringify(created));
    }
    const versionUrn = encodeURIComponent(created.included[0].id);

    const custom = await postCustomItemDetails(
      tokens.write, projectId, versionUrn,
      {
        titleLine: row.titleLine,
        fileDescription: row.fileDescription,
        status: row.status,
        documentClassification: row.documentClassification,
        extra: row.extra,
        fileName,
      },
      defs, defaults
    );
    if (custom && custom.errors) {
      throw new Error('Custom-attributes batch update failed: ' + JSON.stringify(custom.errors));
    }
    return created.included[0].id; // un-encoded URN for storage
  }

  // Upload all not-yet-uploaded rows. Mutates each row's tracking fields and
  // calls onRowDone(row) after each (success or failure) so progress persists.
  // Returns { total, attempted, succeeded, failed }.
  async function uploadRows(rows, projectId, { onRowDone, log } = {}) {
    log = log || (() => {});
    // Heading rows are organisational only — never uploaded. Rows flagged as
    // already existing in Forma (uploadSkipped) are excluded too.
    const docRows = rows.filter(r => r.type !== 'heading');
    const pending = docRows.filter(r => r.uploaded !== true && !r.uploadSkipped);
    log(`Uploading ${pending.length} of ${docRows.length} document row(s) (headings + already-uploaded skipped).`, 'info');
    if (pending.length === 0) return { total: rows.length, attempted: 0, succeeded: 0, failed: 0 };

    const tokens = {
      create: await getAccessToken('data:create'),
      write: await getAccessToken('data:write'),
      read: await getAccessToken('data:read'),
    };
    const defsCache = new Map();

    let succeeded = 0;
    let failed = 0;
    for (const row of pending) {
      const name = buildFileName(row);
      try {
        const urn = await uploadOne(row, projectId, tokens, defsCache, log);
        row.uploaded = true;
        row.accFileUrn = urn;
        row.uploadedAt = new Date().toISOString();
        row.uploadError = null;
        succeeded++;
        log(`Uploaded ${name}`, 'success');
      } catch (err) {
        const message = err && err.message ? err.message : String(err);
        row.uploaded = false;
        row.uploadError = message;
        failed++;
        log(`Failed: ${name} — ${message}`, 'error');
      }
      if (onRowDone) await onRowDone(row);
    }

    const summary = { total: docRows.length, attempted: pending.length, succeeded, failed };
    log(
      failed === 0
        ? `All ${succeeded} row(s) uploaded to ACC.`
        : `${succeeded} of ${pending.length} uploaded; ${failed} failed.`,
      failed === 0 ? 'success' : 'error'
    );
    return summary;
  }

  return { uploadRows };
})();
