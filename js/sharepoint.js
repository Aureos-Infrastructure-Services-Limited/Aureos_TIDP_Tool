// =====================================================================
// SharePoint persistence client (via Power Automate HTTP flows)
// =====================================================================
// A TIDP register is stored in ONE SharePoint list ("TIDPs"). Each list item is
// one TIDP, uniquely keyed by Project_ID (Forma UUID) + Company. Columns:
//
//   Project_ID    (Single line of text, indexed)  — Forma project UUID
//   Project_Name  (Single line of text)           — human-readable, for browsing
//   Project_Code  (Single line of text)           — project code/number (optional)
//   Sub_Project   (Single line of text, indexed)  — framework sub-project folder URN
//                                                    (empty '' for normal projects)
//   Company       (Single line of text, indexed)  — from Forma's companies list
//   TIDP_Data     (Multiple lines of text, plain) — JSON.stringify of the TIDP
//                                                    data object (see shape below)
//
// A TIDP is uniquely keyed by Project_ID + Sub_Project + Company, so each
// framework sub-project (e.g. SPEN BV vs XW) keeps an independent register.
// The readable sub-project name travels inside TIDP_Data (data.subProjectName).
//
// Concurrency token ("etag"): NOT a column. The client treats it as an opaque
// string and just round-trips it. Return the built-in `Modified` value as the
// "etag" (recommended) or the connector's `@odata.etag`. If you don't implement
// the concurrency check, return null and saving is last-write-wins (the local
// IndexedDB cache still prevents data loss on a crash).
//
// The browser never touches SharePoint directly — three SAS-signed Power
// Automate flows mediate every call. URLs live in CONFIG.flows.
//
// ---------------------------------------------------------------------
//  TIDP data object (what goes in TidpData, and what `data` is below)
// ---------------------------------------------------------------------
//  {
//    "schemaVersion": 1,
//    "projectId": "b.24d2d632-…",
//    "company": "Keltbray",
//    "updatedBy": "user@aureos.com",
//    "updatedAt": "2026-05-21T10:30:00Z",
//    "rows": [ {
//        "id": "r-1716284400000-ab12",      // stable client row id
//        "projectPin","originator","functionalBreakdown","spatialBreakdown",
//        "form","discipline","number",       // Information Identification
//        "titleLine","fileDescription","status","documentClassification",
//        "targetFolderUrn","targetFolderName",
//        "templateUrn","templateName",
//        "uploaded": false,                   // per-row ACC upload tracking
//        "accFileUrn": null, "uploadedAt": null, "uploadError": null
//    } ]
//  }
//
// =====================================================================
//  FLOW CONTRACT — build these three flows in Power Automate
// =====================================================================
//
//  (1) TIDP_Get   — "When an HTTP request is received" (POST)
//      Request body:   { "projectId": "...", "subProject": "...", "company": "..." }
//      Steps: "Get items" from the TIDPs list with an OData filter:
//             Project_ID  eq '@{triggerBody()?['projectId']}' and
//             Sub_Project eq '@{triggerBody()?['subProject']}' and
//             Company     eq '@{triggerBody()?['company']}'     (Top count 1)
//             (subProject is '' for normal projects.)
//      Respond 200:
//        found:   { "found": true,
//                   "itemId": <ID>,
//                   "etag":   "@{outputs('Get_items')?['body/value'][0]?['@odata.etag']}",
//                   "data":   <TIDP_Data column, the JSON string> }
//        missing: { "found": false }
//      (data may be returned as a STRING or an object — the client parses both.)
//
//  (2) TIDP_Upsert — "When an HTTP request is received" (POST)
//      Request body:
//        { "projectId":"...", "projectName":"...", "projectCode":"...",
//          "subProject":"...", "subProjectName":"...", "company":"...",
//          "itemId": <ID>|null,      // null => create, else update that item
//          "etag":  "\"3\""|null,    // expected etag for optimistic concurrency
//          "data":  { …TIDP data object… } }   // sent as an OBJECT
//      Steps:
//        - itemId null  -> "Create item": Project_ID=projectId, Project_Name=projectName,
//             Project_Code=projectCode, Sub_Project=subProject, Company=company,
//             TIDP_Data = @{string(triggerBody()?['data'])}
//             (optionally store subProjectName in a readable column if you add one)
//        - itemId set    -> "Get item" by id; if its current @odata.etag != @etag,
//             respond 200 with { "conflict": true, "currentEtag": "...",
//                                "currentData": <TIDP_Data string> } and DO NOT write.
//             otherwise "Update item": TIDP_Data = @{string(triggerBody()?['data'])}
//             (and refresh Project_Name / Project_Code if you like).
//      Respond 200 (success): { "itemId": <ID>, "etag": "<new @odata.etag>" }
//
//  (3) TIDP_List  — "When an HTTP request is received" (POST)   [optional]
//      Request body:   { "projectId": "..." }
//      Steps: "Get items" filter Project_ID eq '@{...projectId}'.
//      Respond 200:    { "items": [ { "itemId": <ID>, "company": "Keltbray",
//                                     "updatedAt": "<Modified>" } ] }
// =====================================================================

const SharePoint = (() => {
  function isConfigured(url) {
    return typeof url === 'string' && /^https:\/\//.test(url) && !url.includes('PASTE_');
  }

  async function postFlow(url, body, label) {
    if (!isConfigured(url)) {
      throw new Error(
        `${label}: Power Automate flow URL is not configured in config.js. ` +
        `Paste the flow's HTTP POST URL into CONFIG.flows.`
      );
    }
    const resp = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    if (!resp.ok) {
      const text = await resp.text().catch(() => '');
      throw new Error(`${label}: flow returned HTTP ${resp.status}. ${text}`.trim());
    }
    // Flows reply 200 with JSON; tolerate an empty body (treat as {}).
    const text = await resp.text();
    return text ? JSON.parse(text) : {};
  }

  // Returns { found, itemId, etag, data } — data is the parsed TIDP object.
  // Power Automate's Respond action may stringify TidpData; normalise either shape.
  // subProject is the sub-project folder URN ('' for normal projects).
  async function getTidp(projectId, subProject, company) {
    const res = await postFlow(CONFIG.flows.tidpGet, { projectId, subProject: subProject || '', company }, 'TIDP_Get');
    if (!res || res.found === false) return { found: false };
    return {
      found: true,
      itemId: res.itemId,
      etag: res.etag || null,
      data: typeof res.data === 'string' ? JSON.parse(res.data) : res.data,
    };
  }

  // Creates (itemId null) or updates a TIDP. Returns either
  // { itemId, etag } on success, or { conflict:true, currentEtag, currentData }.
  async function upsertTidp({ projectId, projectName, projectCode, subProject, subProjectName, company, itemId, etag, data }) {
    const res = await postFlow(
      CONFIG.flows.tidpUpsert,
      {
        projectId,
        projectName: projectName ?? null,
        projectCode: projectCode ?? null,
        subProject: subProject || '',
        subProjectName: subProjectName ?? null,
        company,
        itemId: itemId ?? null,
        etag: etag ?? null,
        data,
      },
      'TIDP_Upsert'
    );
    if (res && res.conflict) {
      return {
        conflict: true,
        currentEtag: res.currentEtag || null,
        currentData: typeof res.currentData === 'string'
          ? JSON.parse(res.currentData)
          : res.currentData,
      };
    }
    return { itemId: res.itemId, etag: res.etag || null };
  }

  // Lists all TIDPs (companies) under a project. Returns [].
  async function listTidps(projectId) {
    const res = await postFlow(CONFIG.flows.tidpList, { projectId }, 'TIDP_List');
    return (res && res.items) || [];
  }

  return { getTidp, upsertTidp, listTidps, isConfigured };
})();
