// =====================================================================
// Aureos TIDP Tool — central configuration
// =====================================================================
// Everything environment-specific lives here so URLs/IDs can be rotated
// without touching logic. This file is shipped to the browser, so it must
// not contain any true secret. The Autodesk client id is a PKCE public
// client (safe to ship); the Power Automate URLs are SAS-signed — for an
// internal tool this is the accepted trade-off (see project notes).
// =====================================================================

const CONFIG = {
  app: {
    name: 'Aureos TIDP Tool',
    version: 'v2.0.0-dev',
  },

  // ---- Autodesk Platform Services (APS / ACC / Forma) ----
  autodesk: {
    // PKCE public client id — replaces a client secret entirely, safe in-browser.
    apsClientId: 'rIZ4T6uq2qbVGsBucgGz8zwSPPrENzupOQGkO9ii01U4nNT0',
    hubId: 'b.24d2d632-e01b-4ca0-b988-385be827cb04',
    accountId: '24d2d632-e01b-4ca0-b988-385be827cb04',
    scopes: 'data:read data:write data:create',
  },

  // ---- Power Automate HTTP flows (SAS-signed URLs) ----
  // Existing flows carried over from ACC_TIDP_File_Uploader. The token + project
  // flows are reused as-is. The TIDP_* flows are NEW and must be created in
  // Power Automate against the contract documented in sharepoint.js — paste the
  // generated "HTTP POST URL" values below.
  flows: {
    // 2-legged APS token proxy. POST { scope } -> { access_token }.
    accessToken:
      'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/df0aebc4d2324e98bcfa94699154481f/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=igiodIb-lGf7MTGYIlPATMr-JbyDeztuALW5F6IIaNs',

    // Project list for the signed-in user. POST { userID, requestType } -> [ { name, id } ].
    projects:
      'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/30f57be09dd04690be4212eb4ed6df65/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=AKQMd6IhhtwV5Rid6zC7KTH3LPtniMWevgkP9UlSKko',

    // Per-project framework config stored in SharePoint: folder arrays,
    // deliverable (target) folders, template folder. POST { project_Name }
    // -> { type, data:[ { folder_array, folder_array_deliverables, templateFolder } ] }.
    projectFramework:
      'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/aa3b3f6ba93f4901acef15184cd5b8de/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=rsVMeC9t3eP3LkX1-vcOI2Xk4M-aopqMjV8W_7Y-LF4',

    // NEW — TIDP register stored in a SharePoint list. See sharepoint.js for the contract.
    tidpGet: 'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/81489d3fe562464e96b4b1db8ff0c0e6/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=qsa1ZBLjazKCURWFvldImTomIY8sssCxYIqr4O4o8x0',
    tidpUpsert: 'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/e9ad18b9001e4988aa541afe4aaf46b3/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=c35ZGXAVLqLcuZtbP7V2-7eifX2_5W2iaBM8FA3-35g',
    tidpList: 'https://default917b4d06d2e9475983a3e7369ed74e.8f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/b9fbd5a80913428cb96fe9ec5d291199/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=BLrSaSyqkgF7m7Vd_9B9kSDgObkw-VkVr3CUH_tW6J4',
  },

  // ---- TIDP data model ----
  // Revision is fixed by Aureos convention and intentionally not editable.
  tidp: {
    revisionDefault: 'P01.01',
    schemaVersion: 1,
  },
};

// The active project's naming standard, set by app.js when a project loads.
// The grid's Information-Identification columns and the file-name concatenation
// are driven entirely by this, so projects with different naming standards show
// their own fields (names, count, order). Each field: { name, options, freeText }.
// Row IIA values are stored in row.iia keyed by field name.
const Naming = { fields: [], delimiter: '-', numberField: null };

// Identify which naming field is the document Number (the auto-generated one):
// prefer a field whose name mentions number/no/num, else the last free-text
// field, else the last field.
function findNumberFieldName(fields) {
  if (!fields || !fields.length) return null;
  const named = fields.find(f => /(^|[^a-z])(number|num|no\.?)([^a-z]|$)/i.test(f.name));
  if (named) return named.name;
  const free = fields.filter(f => f.freeText);
  if (free.length) return free[free.length - 1].name;
  return fields[fields.length - 1].name;
}

// Zero-pad a NUMERIC field value to its minimum length (e.g. "1" -> "0001" when
// minLength is 4). Only pads pure-digit values that are shorter than the minimum;
// longer values (up to the standard's maxLength) are left as-is.
function padNamingValue(field, value) {
  const v = String(value || '').trim();
  if (field && field.numeric && field.minLength && /^\d+$/.test(v)) return v.padStart(field.minLength, '0');
  return v;
}

// File name = the naming-standard field values, in order, joined by the
// standard's delimiter (matches the old "Information identification" concat).
function buildFileName(row) {
  const iia = (row && row.iia) || {};
  return Naming.fields.map(f => padNamingValue(f, iia[f.name])).join(Naming.delimiter);
}
