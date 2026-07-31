// =====================================================================
// Autodesk Construction Cloud (ACC) API layer
// =====================================================================
// Pure data functions ported from ACC_TIDP_File_Uploader. No DOM here —
// callers (app.js / grid.js) own the UI. App tokens come from the Power
// Automate token proxy (CONFIG.flows.accessToken); user identity comes from
// login.js. Forma project ids are passed WITHOUT the "b." prefix; endpoints
// add it where required.
// =====================================================================

// 2-legged APS token for a given scope, via the Power Automate proxy.
async function getAccessToken(scope) {
  const resp = await fetch(CONFIG.flows.accessToken, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ scope }),
  });
  const data = await resp.json();
  return data.access_token;
}

// Project list for the signed-in user (filtered server-side by the flow).
async function fetchProjects() {
  const resp = await fetch(CONFIG.flows.projects, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      userID: sessionStorage.getItem('userID'),
      requestType: 'tidpUploader',
    }),
  });
  return resp.json();
}

// Returns [{ ProjectName, ProjectID }] sorted by name.
async function listProjects() {
  const raw = await fetchProjects();
  const list = (raw || []).map(p => ({ ProjectName: p.name, ProjectID: p.id }));
  list.sort((a, b) => a.ProjectName.localeCompare(b.ProjectName));
  return list;
}

// Per-project framework config from SharePoint (folder arrays, template folder).
async function getProjectFramework(projectName) {
  const resp = await fetch(CONFIG.flows.projectFramework, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ project_Name: projectName }),
  });
  return resp.json();
}

// ---- Generic ACC Data Management calls ----
async function accGet(url, token) {
  const resp = await fetch(url, { method: 'GET', headers: { Authorization: 'Bearer ' + token } });
  return resp.json();
}

function getFolderItems(folderId, token, projectId) {
  return accGet(
    `https://developer.api.autodesk.com/data/v1/projects/b.${projectId}/folders/${folderId}/contents`,
    token
  );
}

function getFolderDetails(token, projectId, folderId) {
  return accGet(
    `https://developer.api.autodesk.com/data/v1/projects/b.${projectId}/folders/${folderId}`,
    token
  );
}

// Full naming-standard definition: { fields:[{name, options:[{value,description}], …}],
// delimiter }. Field names/order vary per project, so the grid is built from this.
function getNamingStandardForProject(token, nsId, projectId) {
  return accGet(
    `https://developer.api.autodesk.com/bim360/docs/v1/projects/${projectId}/naming-standards/${nsId}`,
    token
  ).then(d => (d && d.definition ? d.definition : { fields: [] }));
}

// Doc custom-attribute definitions for a folder (Status, Document Classification, …).
function getItemCustomDetails(token, projectId, folderId) {
  return accGet(
    `https://developer.api.autodesk.com/bim360/docs/v1/projects/${projectId}/folders/${folderId}/custom-attribute-definitions`,
    token
  ).then(d => (d ? d.results : []));
}

// Items inside the template folder -> [{ templateID(tip urn), templateName }].
async function getTemplateFiles(token, projectId, templateFolderId) {
  const res = await getFolderItems(templateFolderId, token, projectId);
  return (res.data || []).map(opt => ({
    templateID: opt.relationships.tip.data.id,
    templateName: opt.attributes.displayName,
  }));
}

// The signed-in user's roles + company on a project (ACC Construction Admin API).
// Returns { found, roles:[names], companyName, accountAdmin, projectAdmin } or null
// if it couldn't be determined (caller decides how to handle that).
async function getUserPermissions(projectId, email) {
  if (!email) return null;
  try {
    const token = await getAccessToken('account:read data:read');
    const url = `https://developer.api.autodesk.com/construction/admin/v1/projects/${projectId}/users?filter[email]=${encodeURIComponent(email)}`;
    const resp = await fetch(url, { headers: { Authorization: 'Bearer ' + token } });
    if (!resp.ok) { console.warn('getUserPermissions: HTTP ' + resp.status); return null; }
    const data = await resp.json();
    const u = (data.results || [])[0];
    if (!u) return { found: false, roles: [], companyName: '', accountAdmin: false, projectAdmin: false };
    const al = u.accessLevels || {};
    return {
      found: true,
      roles: (u.roles || []).map(r => r.name).filter(Boolean),
      companyName: u.companyName || '',
      accountAdmin: !!al.accountAdmin,
      projectAdmin: !!al.projectAdmin,
    };
  } catch (e) {
    console.warn('getUserPermissions failed:', e);
    return null;
  }
}

// Parse a per-company WIP folder path into its code + company name, e.g.
// "0C.WIP / AUT - Aureos Technical Solutions" -> { code:"AUT", company:"Aureos Technical Solutions" }.
// The code doubles as the Originator naming-code default. Falls back to the raw
// final segment (and empty code) if there's no "CODE - " prefix.
function parseWipFolder(folderPath) {
  const seg = String(folderPath || '').split('/').pop().trim();
  const m = seg.match(/^([A-Za-z0-9]+)\s*-\s*(.+)$/);
  return m ? { code: m[1].trim(), company: m[2].trim() } : { code: '', company: seg };
}

// ACC doc list-attribute values can appear under arrayValues/values/options,
// as strings or {value,name,description} objects. Normalise to string[].
function extractAttributeValues(attr) {
  if (!attr) return [];
  const raw = attr.arrayValues || attr.values || attr.options || [];
  return raw
    .map(v => {
      if (typeof v === 'string') return v;
      if (v && typeof v === 'object') return v.value || v.name || v.description || '';
      return String(v);
    })
    .filter(Boolean);
}

// Same source, but keep the description so the grid dropdown can show value +
// description. Returns [{ value, description }].
function extractAttributeOptions(attr) {
  if (!attr) return [];
  const raw = attr.arrayValues || attr.values || attr.options || [];
  return raw
    .map(v => {
      if (typeof v === 'string') return { value: v, description: '' };
      if (v && typeof v === 'object') return { value: v.value || v.name || '', description: v.description || '' };
      return { value: String(v), description: '' };
    })
    .filter(o => o.value);
}

// ---------------------------------------------------------------------
// Resolve everything the grid's dropdowns need for one project.
// Mirrors getAllACCFolders() from the old tool but RETURNS data instead of
// building an Excel file. Uses the framework SharePoint flow for the folder
// arrays + template folder (avoids slow full-tree crawls / rate limits).
//
// Returns:
//   {
//     namingFields,          // [{ name, options:[{value,description}], freeText }] in order
//     namingDelimiter,       // string joining the fields into the file name
//     templates,             // [{ templateID, templateName }]
//     companies,             // [{ company, folderID, folderPath }] — one per WIP folder.
//                            //   The company list IS the set of WIP folders; selecting a
//                            //   company locks the upload target to its folder.
//     statusOptions,         // [{ value, description }]
//     docClassificationOptions, // [{ value, description }]
//   }
// ---------------------------------------------------------------------
// Single projects return the full shape above with isFramework:false. Framework
// projects return { isFramework:true, subProjects:[{urn,name,path}], childFolders,
// templateFolderId, templates } — the per-sub-project naming/companies/options are
// loaded on demand by loadSubProjectMetadata once a sub-project is chosen.
async function loadProjectMetadata(projectId, projectName) {
  const token = await getAccessToken('data:read');
  const framework = await getProjectFramework(projectName);
  if (framework && framework.type === 'framework') {
    return loadFrameworkBase(token, projectId, framework);
  }
  return loadSingleProject(token, projectId, framework);
}

function buildNamingFields(namingDef) {
  return (namingDef.fields || []).map(f => ({
    name: f.name,
    options: f.options || [],
    freeText: !(f.options && f.options.length),
    numeric: String(f.type || '').toUpperCase() === 'NUMERIC',
    minLength: f.minLength || 0,   // pad numeric values up to this many digits
    maxLength: f.maxLength || 0,
  }));
}

// Naming standard from a WIP folder's extension data.
async function loadNamingFromWip(token, projectId, wipFolderId) {
  const details = await getFolderDetails(token, projectId, wipFolderId);
  const nsId = details?.data?.attributes?.extension?.data?.namingStandardIds?.[0];
  const def = nsId ? await getNamingStandardForProject(token, nsId, projectId) : { fields: [] };
  return { namingFields: buildNamingFields(def), namingDelimiter: def.delimiter || '-' };
}

// Status + Document Classification options for a folder (project-level attributes),
// plus any extra columns the project opts into. One custom-attribute-definitions
// fetch serves all three.
async function loadDocAttributeOptions(token, projectId, folderId, extraNames, namingFields) {
  const attrs = await getItemCustomDetails(token, projectId, folderId);
  return {
    statusOptions: extractAttributeOptions((attrs || []).find(a => a && a.name === 'Status')),
    docClassificationOptions: extractAttributeOptions((attrs || []).find(a => a && a.name === 'Document Classification')),
    extraFields: resolveExtraFields(extraNames, attrs, namingFields),
  };
}

// Attributes that already have their own dedicated grid column — an extra column
// naming one of these would render it twice.
const CORE_ATTRIBUTE_NAMES = [
  'Title Line 1', 'Revision', 'File Description', 'Status', 'Document Classification',
];

// The project's opted-in extra columns, from the framework list's TIDP_Extra_Columns.
// Accepts a JSON array (["Project Stage"]) or a comma-separated string, so a
// doc controller can type either into SharePoint. Blank/absent -> [].
function parseExtraColumnNames(entry) {
  const raw = entry && entry.TIDP_Extra_Columns;
  if (!raw) return [];
  const s = String(raw).trim();
  if (!s) return [];
  let names = [];
  try {
    const parsed = JSON.parse(s);
    names = Array.isArray(parsed)
      ? parsed.map(v => (typeof v === 'string' ? v : v && v.name))
      : [];
  } catch (e) {
    names = s.split(','); // not JSON — treat as a plain comma-separated list
  }
  return names.map(n => String(n || '').trim()).filter(Boolean);
}

// Match each opted-in column name to its ACC custom-attribute definition on the
// target folder. ACC owns the type/options/id; SharePoint only says WHICH columns
// to show. A name with no matching definition can't be written to ACC, so it's
// dropped with a reason (surfaced in the tool log rather than failing silently).
function resolveExtraFields(names, attrs, namingFields) {
  const namingNames = (namingFields || []).map(f => String(f.name).toLowerCase());
  const skip = CORE_ATTRIBUTE_NAMES.map(n => n.toLowerCase()).concat(namingNames);
  const seen = new Set();
  const fields = [];

  (names || []).forEach(name => {
    const key = name.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    if (skip.includes(key)) {
      fields.push({ name, unavailable: 'already shown as a built-in column' });
      return;
    }
    const def = (attrs || []).find(a => a && String(a.name).toLowerCase() === key);
    if (!def) {
      fields.push({ name, unavailable: 'not defined as a custom attribute on this folder in ACC' });
      return;
    }
    const options = extractAttributeOptions(def);
    fields.push({
      name: def.name,           // ACC's spelling wins, so the header matches ACC
      id: def.id,
      options,
      freeText: !options.length,
    });
  });
  return fields;
}

// --- Single (non-framework) project ---
async function loadSingleProject(token, projectId, framework) {
  let allFolders = [], targetFolders = [], templateFolderId = null;
  if (framework && framework.data && framework.data[0]) {
    allFolders = JSON.parse(framework.data[0].folder_array || '[]');
    targetFolders = JSON.parse(framework.data[0].folder_array_deliverables || '[]');
    if (framework.data[0].templateFolder) templateFolderId = JSON.parse(framework.data[0].templateFolder)[0].folderID;
  }

  let naming = { namingFields: [], namingDelimiter: '-' };
  const wip = allFolders.filter(f => f.folderPath && f.folderPath.includes('0C.WIP /'));
  if (wip.length) naming = await loadNamingFromWip(token, projectId, wip[0].folderID);

  let templates = [];
  if (templateFolderId) templates = await getTemplateFiles(token, projectId, templateFolderId);

  const extraNames = parseExtraColumnNames(framework && framework.data && framework.data[0]);
  let opts = { statusOptions: [], docClassificationOptions: [], extraFields: [] };
  if (targetFolders.length) {
    opts = await loadDocAttributeOptions(
      token, projectId, targetFolders[0].folderID, extraNames, naming.namingFields
    );
  }

  const companies = targetFolders
    .filter(f => /wip/i.test(f.folderPath || ''))
    .map(f => { const p = parseWipFolder(f.folderPath); return { company: p.company, code: p.code, folderID: f.folderID, folderPath: f.folderPath }; })
    .filter(c => c.company)
    .sort((a, b) => a.company.localeCompare(b.company));

  const scanRoots = deliverableRoots(allFolders, '');
  return { isFramework: false, ...naming, templates, companies, scanRoots, ...opts };
}

// --- Framework project: base load (sub-project list + shared templates) ---
// Frameworks come in two shapes: a single Child entry whose framework_folder_array
// lists the sub-projects directly (e.g. SPEN), OR multiple Child entries — one per
// region grouping folder — each listing that region's sub-projects (e.g. GSP:
// Axminster/Chickerell/…). We aggregate sub-projects across ALL Child entries and
// tag each with its region; their folder lists are merged so a chosen sub-project's
// WIP folder can be resolved.
async function loadFrameworkBase(token, projectId, framework) {
  const entries = framework.data || [];
  const lineage = e => (e.Framework_lineage && e.Framework_lineage.Value) || '';
  const parent = entries.find(e => lineage(e) === 'Parent')
    || entries.find(e => e.templateFolder && e.templateFolder !== '[]') || entries[0] || {};
  let children = entries.filter(e => lineage(e) === 'Child');
  if (!children.length) {
    const fb = entries.find(e => e.framework_folder_array);
    if (fb) children = [fb];
  }

  let templateFolderId = null;
  try { if (parent.templateFolder) templateFolderId = JSON.parse(parent.templateFolder)[0].folderID; } catch (e) {}
  // Templates must never block the sub-project list — load best-effort.
  let templates = [];
  if (templateFolderId) {
    try { templates = await getTemplateFiles(token, projectId, templateFolderId); }
    catch (e) { console.warn('Framework template load failed:', e); }
  }

  const subProjects = [];
  let childFolders = [];
  children.forEach(child => {
    const region = child.Sub_folder_name || '';
    try {
      JSON.parse(child.framework_folder_array || '[]').forEach(f => {
        if (f.folderID && (f.folderNameEnd || f.folderPath)) {
          subProjects.push({ urn: f.folderID, name: f.folderNameEnd || f.folderPath, path: f.folderPath, region });
        }
      });
    } catch (e) {}
    try { childFolders = childFolders.concat(JSON.parse(child.folder_array || '[]')); } catch (e) {}
  });
  subProjects.sort((a, b) => (a.region || '').localeCompare(b.region || '') || a.name.localeCompare(b.name));

  // Extra columns are project-wide config, so they're read from the Parent entry
  // (the same entry that holds the shared template folder) and apply to every
  // sub-project/region under the framework.
  const extraColumnNames = parseExtraColumnNames(parent);

  return { isFramework: true, subProjects, childFolders, templateFolderId, templates, extraColumnNames };
}

// --- Framework: metadata for one chosen sub-project (companies, naming, options) ---
// `base` is the object returned by loadFrameworkBase. Resolves the sub-project's
// 0C.WIP folder, lists its company subfolders, and reads the naming standard +
// doc-attribute options from that WIP folder.
async function loadSubProjectMetadata(projectId, subProject, base) {
  const token = await getAccessToken('data:read');
  const wip = (base.childFolders || []).find(cf => {
    const end = (cf.folderNameEnd || String(cf.folderPath || '').split('/').pop() || '').trim().toUpperCase();
    return end === '0C.WIP' && String(cf.folderPath || '').startsWith(subProject.path);
  });
  if (!wip) {
    return { isFramework: true, namingFields: [], namingDelimiter: '-', templates: base.templates || [], companies: [], statusOptions: [], docClassificationOptions: [], wipMissing: true };
  }

  const res = await getFolderItems(wip.folderID, token, projectId);
  const companies = ((res && res.data) || [])
    .filter(it => it.type === 'folders')
    .map(it => {
      const name = it.attributes.displayName;
      const p = parseWipFolder(name);
      return { company: p.company, code: p.code, folderID: it.id, folderPath: subProject.name + ' / 0C.WIP / ' + name };
    })
    .filter(c => c.company)
    .sort((a, b) => a.company.localeCompare(b.company));

  const naming = await loadNamingFromWip(token, projectId, wip.folderID);
  const opts = await loadDocAttributeOptions(
    token, projectId, wip.folderID, base.extraColumnNames, naming.namingFields
  );
  const scanRoots = deliverableRoots(base.childFolders || [], subProject.path);
  return { isFramework: true, ...naming, templates: base.templates || [], companies, scanRoots, ...opts };
}

// =====================================================================
// Duplicate-file check: scan the deliverable folders for existing file names
// =====================================================================
// Classify a deliverable folder by its name into the categories we scan.
// Tolerates naming variants: "SHARED TO CLIENT", "SHARED_TO_CLIENT", "CLIENT_SHARED",
// "CLIENT SHARED", a bare "CLIENT" folder, etc. (order-independent).
function classifyDeliverable(name) {
  const u = String(name || '').toUpperCase();
  if (u.includes('CLIENT') && u.includes('SHARED')) return 'SHARED_TO_CLIENT';
  if (u.includes('PUBLISHED')) return 'PUBLISHED';
  if (u.includes('SHARED')) return 'SHARED';
  if (u.includes('WIP')) return 'WIP';
  if (u.includes('CLIENT')) return 'SHARED_TO_CLIENT'; // a bare "CLIENT" folder
  return null;
}

// The SHARED / SHARED_TO_CLIENT / PUBLISHED root folders directly under a project
// (prefix '') or sub-project (prefix = its path). WIP is excluded — the company's
// WIP folder is scanned separately via the locked target. Returns [{ category, name, folderID }].
function deliverableRoots(folderList, prefix) {
  const roots = [];
  (folderList || []).forEach(f => {
    const path = String(f.folderPath || '');
    const end = f.folderNameEnd || path.split('/').pop().trim();
    const isRoot = prefix ? (path === prefix + ' / ' + end) : (path.trim() === String(end).trim());
    if (!isRoot) return;
    const cat = classifyDeliverable(end);
    if (cat && cat !== 'WIP') roots.push({ category: cat, name: end, folderID: f.folderID });
  });
  return roots;
}

const _sleep = ms => new Promise(r => setTimeout(r, ms));

// Recursively gather existing file base-names (extension stripped) under the
// given folders. Returns Map(baseNameLower -> folderPath where first found).
// Guarded by depth + folder-count caps so a huge tree can't run away.
async function scanExistingFiles(projectId, scanFolders) {
  const token = await getAccessToken('data:read');
  const found = new Map();
  const guard = { count: 0, max: 600 };
  for (const sf of scanFolders) {
    if (!sf || !sf.folderID) continue;
    await crawlFolder(token, projectId, sf.folderID, sf.name || '', found, 0, guard);
  }
  return found;
}

async function crawlFolder(token, projectId, folderId, label, found, depth, guard) {
  if (depth > 6 || guard.count >= guard.max) return;
  guard.count++;
  await _sleep(40); // be gentle on the Data Management API
  // A folder that doesn't exist / was renamed / isn't accessible must not abort
  // the whole scan — skip it and carry on.
  let res;
  try { res = await getFolderItems(folderId, token, projectId); }
  catch (e) { console.warn('Scan: could not read folder ' + label, e); return; }
  const data = (res && res.data) || [];
  for (const it of data) {
    if (it.type === 'items') {
      const dn = it.attributes && it.attributes.displayName;
      if (dn) {
        const base = String(dn).replace(/\.[^.\/]+$/, '').trim().toLowerCase();
        if (base && !found.has(base)) found.set(base, label);
      }
    } else if (it.type === 'folders') {
      const sub = (it.attributes && it.attributes.displayName) || '';
      await crawlFolder(token, projectId, it.id, label ? label + ' / ' + sub : sub, found, depth + 1, guard);
    }
  }
}
