// =====================================================================
// App orchestration / state
// =====================================================================
// Wires login -> ACC metadata -> SharePoint persistence -> local cache ->
// editable grid -> ACC upload. The flow:
//   1. Boot: await login, load project list.
//   2. Pick project: load ACC metadata (naming standard, folders, templates,
//      status/doc-class options, companies) and fill the Company selector.
//   3. Pick company + Open: load the TIDP from SharePoint and the local cache,
//      resolve any conflict, render the grid.
//   4. Edits: written to the cache immediately (crash-safe) and saved to
//      SharePoint on a short debounce (optimistic concurrency via etag).
//   5. Upload: push not-yet-uploaded rows to ACC, persisting per-row progress.
// =====================================================================

const App = (() => {
  const state = {
    projectId: null,
    projectName: null,
    isFramework: false,
    frameworkBase: null,   // base metadata for a framework project (sub-projects, templates)
    subProjects: [],       // [{ urn, name, path }] for framework projects
    subProject: null,      // { urn, name, path } selected sub-project
    perm: null,            // { roles, companyName, accountAdmin, projectAdmin } from ACC
    canEditAll: true,      // privileged (DC / TIDP_Editor / admin) → all companies
    userCompany: '',       // the user's Forma company (restricts non-privileged users)
    company: null,
    companyCode: null,     // the WIP folder code for the selected company (= Originator code)
    companies: [],         // [{ company, code, folderID, folderPath }] from WIP folders
    targetFolder: null,    // { folderID, folderPath } locked from the selected company
    meta: null,            // last-loaded project metadata (naming standard, options…)
    itemId: null,
    loadedEtag: null,
    data: null,            // current TIDP data object (rows live in data.rows)
    spOnline: true,        // false if SharePoint flows aren't configured
    saveTimer: null,
  };

  // ---- small UI helpers ----
  const $ = id => document.getElementById(id);

  function setLoadingStep(stepId, stateName, label) {
    const li = document.querySelector(`#loadingSteps [data-step="${stepId}"]`);
    if (!li) return;
    li.classList.remove('pending', 'active', 'done');
    li.classList.add(stateName);
    const icon = li.querySelector('.step-icon');
    if (icon) icon.textContent = stateName === 'done' ? '✓' : '';
    if (label !== undefined) {
      const l = li.querySelector('.step-label');
      if (l) l.textContent = label;
    }
  }
  const showLoading = () => { const s = $('loadingScreen'); if (s) s.style.display = 'flex'; };
  const hideLoading = () => { const s = $('loadingScreen'); if (s) s.style.display = 'none'; };

  // Size the table scroll area to fill the viewport below it, so the horizontal
  // scrollbar sits at the bottom of the visible table rather than the whole page.
  function adjustTableHeight() {
    const wrap = document.querySelector('.tidp-table-wrap');
    if (!wrap || $('tidpSection').hidden) return;
    const top = wrap.getBoundingClientRect().top;
    // The log is now a fixed right-side drawer, so it no longer steals table height.
    wrap.style.height = Math.max(160, window.innerHeight - top - 16) + 'px';
  }

  // ---- log drawer ----
  function setLogOpen(open) {
    const drawer = $('uploadLogPanel');
    const toggle = $('logToggle');
    if (drawer) drawer.hidden = !open;
    if (toggle) {
      toggle.style.display = open ? 'none' : '';
      if (open) toggle.classList.remove('log-toggle--unread');
    }
  }
  function toggleLog() { setLogOpen($('uploadLogPanel').hidden); }

  function log(message, level) {
    const logEl = $('uploadLog');
    if (!logEl) return;
    const entry = document.createElement('div');
    entry.className = 'upload-log__entry upload-log__entry--' + (level || 'info');
    const time = document.createElement('span');
    time.className = 'upload-log__time';
    time.textContent = new Date().toTimeString().slice(0, 8);
    entry.appendChild(time);
    entry.appendChild(document.createTextNode(`[${(level || 'info').toUpperCase()}] ${message}`));
    logEl.appendChild(entry);
    logEl.scrollTop = logEl.scrollHeight;
    // If the drawer is closed, flag the toggle so the user knows there's new output.
    const drawer = $('uploadLogPanel');
    const toggle = $('logToggle');
    if (drawer && drawer.hidden && toggle) toggle.classList.add('log-toggle--unread');
  }

  function setSaveStatus(text, kind) {
    const el = $('saveStatus');
    if (!el) return;
    el.textContent = text;
    el.className = 'save-status save-status--' + (kind || 'idle');
  }

  function emptyData(projectId, company) {
    return {
      schemaVersion: CONFIG.tidp.schemaVersion,
      projectId,
      projectName: state.projectName,
      projectCode: null, // populated only if the projects flow ever returns a code
      subProject: state.subProject ? state.subProject.urn : '',
      subProjectName: state.subProject ? state.subProject.name : null,
      company,
      updatedBy: userDetails ? userDetails.email : null,
      updatedAt: new Date().toISOString(),
      rows: [],
    };
  }

  // ---- boot ----
  async function boot() {
    showLoading();
    setLoadingStep('auth', 'active');
    await loginReady;
    setLoadingStep('auth', 'done');

    setLoadingStep('projects', 'active');
    try {
      comboProjects = await listProjects();
      const input = $('projectSearch');
      input.disabled = false;
      input.placeholder = 'Search ' + comboProjects.length + ' projects…';
    } catch (err) {
      log('Failed to load project list: ' + err.message, 'error');
    }
    setLoadingStep('projects', 'done');
    hideLoading();

    Grid.init({
      tbody: $('tidpTableBody'),
      thead: $('tidpTableHead'),
      onChange: onRowEdited,
      onStructureChange: onRowEdited,
    });

    wireControls();
  }

  function wireControls() {
    setupProjectCombo();
    $('input_subproject').addEventListener('change', onSubProjectChange);
    $('input_company').addEventListener('change', onCompanyChange);
    $('openTidpBtn').addEventListener('click', openTidp);
    $('addRowBtn').addEventListener('click', () => Grid.addRow(rowDefaults()));
    $('addHeadingBtn').addEventListener('click', () => Grid.addHeading());
    $('importBtn').addEventListener('click', () => $('importInput').click());
    $('importInput').addEventListener('change', handleImport);
    $('genNumbersBtn').addEventListener('click', generateNumbers);
    $('saveBtn').addEventListener('click', () => saveNow(true));
    $('validateBtn').addEventListener('click', runValidation);
    $('uploadBtn').addEventListener('click', uploadToAcc);
    $('logToggle').addEventListener('click', toggleLog);
    $('logClose').addEventListener('click', () => setLogOpen(false));
    window.addEventListener('resize', adjustTableHeight);

    // Last-ditch crash safety: ensure the latest edits are in the cache.
    window.addEventListener('beforeunload', () => {
      if (state.data) Cache.markDirty(cacheKeyId(), state.company, state.data);
    });
  }

  // ---- searchable project combobox (mirrors cover-sheet-merger) ----
  let comboProjects = [];
  let comboActive = -1;

  function setupProjectCombo() {
    const input = $('projectSearch');
    const list = $('projectList');
    const open = () => { renderProjectList(input.value); list.hidden = false; };
    const close = () => { list.hidden = true; comboActive = -1; };

    input.addEventListener('focus', open);
    input.addEventListener('input', () => {
      if (state.projectId) selectProject('', '');  // typing invalidates a committed pick
      comboActive = -1;
      open();
    });
    input.addEventListener('keydown', e => {
      const rows = Array.from(list.querySelectorAll('.combo-row'));
      if (e.key === 'ArrowDown') { e.preventDefault(); comboActive = Math.min(comboActive + 1, rows.length - 1); paintActive(rows); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); comboActive = Math.max(comboActive - 1, 0); paintActive(rows); }
      else if (e.key === 'Enter') { e.preventDefault(); if (rows[comboActive]) rows[comboActive].click(); }
      else if (e.key === 'Escape') { close(); }
    });
    document.addEventListener('click', e => { if (!$('projectCombo').contains(e.target)) close(); });
  }

  function paintActive(rows) {
    rows.forEach((r, i) => r.classList.toggle('active', i === comboActive));
    if (rows[comboActive]) rows[comboActive].scrollIntoView({ block: 'nearest' });
  }

  function renderProjectList(query) {
    const list = $('projectList');
    const q = (query || '').trim().toLowerCase();
    const matches = q ? comboProjects.filter(p => p.ProjectName.toLowerCase().includes(q)) : comboProjects;
    if (!matches.length) { list.innerHTML = '<div class="combo-empty">No matching projects</div>'; return; }
    list.innerHTML = '';
    matches.slice(0, 200).forEach(p => {
      const row = document.createElement('div');
      row.className = 'combo-row';
      row.textContent = p.ProjectName;
      row.addEventListener('click', () => {
        $('projectSearch').value = p.ProjectName;
        list.hidden = true;
        comboActive = -1;
        selectProject(p.ProjectID, p.ProjectName);
      });
      list.appendChild(row);
    });
  }

  // ---- project / sub-project / company selection ----

  // Cache key isolates each framework sub-project (so BV and XW don't share a draft).
  function cacheKeyId() {
    return state.subProject ? state.projectId + '::' + state.subProject.urn : state.projectId;
  }

  // A user is privileged (can edit ALL companies) if they hold a Document Controller
  // or TIDP_Editor role, or are an account/project admin. If roles couldn't be read
  // (perm === null) we fail OPEN — this is a UI guardrail, not a security boundary.
  const PRIV_ROLES = ['document controller', 'tidp_editor', 'tidp editor'];
  function isPrivileged(perm) {
    if (!perm) return true;
    if (perm.accountAdmin || perm.projectAdmin) return true;
    return (perm.roles || []).some(r => PRIV_ROLES.includes(String(r).trim().toLowerCase()));
  }

  // Apply a metadata object (single project, or a chosen sub-project) to the grid +
  // naming standard, and fill the Company dropdown (scoped to the user's company
  // when they aren't privileged).
  function applyMetadata(meta) {
    state.meta = meta;
    Naming.fields = meta.namingFields || [];
    Naming.delimiter = meta.namingDelimiter || '-';
    Naming.numberField = findNumberFieldName(Naming.fields);
    Grid.setMetadata(meta);

    // Extra columns are opt-in per project via TIDP_Extra_Columns on the framework
    // list. A name that can't be matched to an ACC attribute is dropped — say so,
    // otherwise a misconfigured column just silently never appears.
    (meta.extraFields || []).forEach(f => {
      if (f.unavailable) log(`Extra column "${f.name}" ignored — ${f.unavailable}.`, 'warn');
    });
    const shown = (meta.extraFields || []).filter(f => !f.unavailable);
    if (shown.length) log(`Extra column(s) enabled: ${shown.map(f => f.name).join(', ')}.`, 'info');

    let companies = meta.companies || [];
    if (!state.canEditAll && state.userCompany) {
      companies = companies.filter(c => c.company.toLowerCase() === state.userCompany.toLowerCase());
    }
    state.companies = companies;

    const companySel = $('input_company');
    companySel.innerHTML = '<option value="">Select a company…</option>';
    companies.forEach(c => {
      const o = document.createElement('option');
      o.value = c.company; o.textContent = c.company;
      companySel.appendChild(o);
    });
    companySel.disabled = false;
    if (!companies.length) {
      log(state.canEditAll
        ? 'No WIP company folders found here — nothing to select.'
        : `Your company "${state.userCompany}" has no WIP folder here — nothing to open.`, 'warn');
    }
  }

  function updateAccessNote() {
    const el = $('accessNote');
    if (!el) return;
    if (!state.projectId) { el.textContent = ''; return; }
    el.textContent = state.canEditAll
      ? 'Access: all companies'
      : `Access: ${state.userCompany || 'your company'} only`;
    el.className = 'access-note' + (state.canEditAll ? ' access-note--all' : '');
  }

  function showSubProjectRow(show) {
    const row = $('subProjectRow');
    if (row) row.hidden = !show;
  }

  function populateSubProjects() {
    showSubProjectRow(true);
    const sel = $('input_subproject');
    sel.innerHTML = '<option value="">Select a sub-project…</option>';
    const regions = [...new Set(state.subProjects.map(s => s.region || ''))];
    const useGroups = regions.length > 1 || (regions.length === 1 && regions[0]);
    const addOption = (parent, sp) => {
      const o = document.createElement('option');
      o.value = sp.urn; o.textContent = sp.name;
      parent.appendChild(o);
    };
    if (useGroups) {
      regions.forEach(reg => {
        const grp = document.createElement('optgroup');
        grp.label = reg || 'Projects';
        state.subProjects.filter(s => (s.region || '') === reg).forEach(sp => addOption(grp, sp));
        sel.appendChild(grp);
      });
    } else {
      state.subProjects.forEach(sp => addOption(sel, sp));
    }
    sel.disabled = false;
    log(`${state.subProjects.length} sub-project(s) found.`, state.subProjects.length ? 'info' : 'warn');
  }

  async function selectProject(projectId, projectName) {
    state.projectId = projectId;
    state.projectName = projectName;
    resetTidpView();
    const companySel = $('input_company');
    companySel.disabled = true;
    companySel.innerHTML = '<option value="">Loading…</option>';
    if (!projectId) {
      companySel.innerHTML = '<option value="">Select a project first…</option>';
      updateAccessNote();
      return;
    }

    showLoading();
    setLoadingStep('auth', 'done');
    setLoadingStep('projects', 'done');
    setLoadingStep('meta', 'active');
    try {
      // Role-based access: read the user's roles + company on this project.
      state.perm = await getUserPermissions(projectId, userDetails && userDetails.email);
      state.canEditAll = isPrivileged(state.perm);
      state.userCompany = (state.perm && state.perm.companyName) || '';
      updateAccessNote();

      const base = await loadProjectMetadata(projectId, projectName);
      state.isFramework = !!base.isFramework;
      if (base.isFramework) {
        state.frameworkBase = base;
        state.subProjects = base.subProjects || [];
        populateSubProjects();
        companySel.innerHTML = '<option value="">Select a sub-project first…</option>'; // company waits for sub-project
      } else {
        showSubProjectRow(false);
        applyMetadata(base);
      }
      setLoadingStep('meta', 'done');
    } catch (err) {
      companySel.innerHTML = '<option value="">Select a company…</option>';
      companySel.disabled = false;
      log('Failed to load project metadata: ' + err.message, 'error');
      setLoadingStep('meta', 'done');
    }
    hideLoading();
  }

  async function onSubProjectChange(e) {
    const sp = state.subProjects.find(s => s.urn === e.target.value) || null;
    state.subProject = sp;
    // New sub-project → clear company + any open TIDP.
    state.company = null; state.companyCode = null; state.targetFolder = null;
    state.itemId = null; state.loadedEtag = null; state.data = null;
    $('openTidpBtn').disabled = true;
    $('tidpSection').hidden = true;
    const companySel = $('input_company');
    if (!sp) { companySel.disabled = true; companySel.innerHTML = '<option value="">Select a sub-project first…</option>'; return; }

    showLoading();
    setLoadingStep('meta', 'active');
    companySel.disabled = true;
    companySel.innerHTML = '<option value="">Loading…</option>';
    try {
      const meta = await loadSubProjectMetadata(state.projectId, sp, state.frameworkBase);
      if (meta.wipMissing) log(`Sub-project "${sp.name}" has no 0C.WIP folder — can't load companies.`, 'warn');
      applyMetadata(meta);
    } catch (err) {
      companySel.disabled = false;
      companySel.innerHTML = '<option value="">Select a company…</option>';
      log('Failed to load sub-project metadata: ' + err.message, 'error');
    }
    setLoadingStep('meta', 'done');
    hideLoading();
  }

  function onCompanyChange(e) {
    const value = e.target.value;
    state.company = value || null;
    const match = state.companies.find(c => c.company === value);
    state.targetFolder = match ? { folderID: match.folderID, folderPath: match.folderPath } : null;
    state.companyCode = match ? match.code : null;
    $('openTidpBtn').disabled = !value;
  }

  // Defaults applied to NEW rows only: Status -> first "S0…" option (most docs
  // are S0), and the Originator naming field -> the company's code (e.g. AUT) if
  // it's a valid option in this project's naming standard.
  function rowDefaults() {
    const d = { iia: {} };
    const statusOpts = (state.meta && state.meta.statusOptions) || [];
    const s0 = statusOpts.find(s => String(s.value).trim().toUpperCase().startsWith('S0'));
    if (s0) d.status = s0.value;

    if (state.companyCode) {
      const fields = (state.meta && state.meta.namingFields) || [];
      const orig = fields.find(f => /orig/i.test(f.name));
      if (orig && orig.options.some(o => o.value === state.companyCode)) {
        d.iia[orig.name] = state.companyCode;
      }
    }
    return d;
  }

  // Import rows from an old-tool Excel TIDP and append them to the table.
  async function handleImport(e) {
    const file = e.target.files && e.target.files[0];
    e.target.value = ''; // allow re-importing the same file
    if (!file || !state.data) return;
    try {
      const res = await TidpImport.parse(file, state.meta);
      res.rows.forEach(pr => {
        if (pr.type === 'heading') state.data.rows.push(Grid.newHeading(pr.label));
        else state.data.rows.push({ ...Grid.newRow(), ...pr });
      });
      applyTargetToRows();
      Grid.setRows(state.data.rows);
      Grid.render();
      res.warnings.forEach(w => log(w, 'warn'));
      log(`Imported ${res.imported} row(s)${res.skipped ? `, skipped ${res.skipped} blank row(s)` : ''}.`, res.imported ? 'success' : 'info');
      if (res.imported) onRowEdited();
    } catch (err) {
      log('Import failed: ' + err.message, 'error');
    }
  }

  // Auto-fill the document Number field, guaranteeing unique file names. Numbers
  // are sequential per "group" (rows sharing all other naming components), so the
  // full Information Identification never collides. Existing numbers are kept.
  function generateNumbers() {
    if (!state.data) return;
    const numField = Naming.numberField;
    if (!numField) { log('This naming standard has no Number field to generate.', 'warn'); return; }
    const numDef = Naming.fields.find(f => f.name === numField);
    const width = (numDef && numDef.minLength) || 4; // pad to the standard's minimum length
    const otherFields = Naming.fields.filter(f => f.name !== numField);
    const groupKey = r => otherFields.map(f => (r.iia && r.iia[f.name]) || '').join('');

    const used = new Map(); // groupKey -> Set of numbers already taken
    const record = (k, n) => { if (!used.has(k)) used.set(k, new Set()); used.get(k).add(n); };
    state.data.rows.forEach(r => {
      if (r.type === 'heading') return;
      const n = String((r.iia && r.iia[numField]) || '').trim();
      if (n) record(groupKey(r), n);
    });

    let filled = 0;
    state.data.rows.forEach(r => {
      if (r.type === 'heading' || r.uploaded) return;
      if (!r.iia) r.iia = {};
      if (String(r.iia[numField] || '').trim()) return;
      const k = groupKey(r);
      if (!used.has(k)) used.set(k, new Set());
      const set = used.get(k);
      let i = 1, s;
      do { s = String(i).padStart(width, '0'); i++; } while (set.has(s));
      set.add(s);
      r.iia[numField] = s;
      filled++;
    });

    log(filled ? `Generated ${filled} document number(s) in "${numField}".` : 'No empty Number fields to fill.', filled ? 'success' : 'info');
    if (filled) { Grid.render(); onRowEdited(); }
  }

  // Stamp the locked WIP target onto every not-yet-uploaded row, so upload.js
  // (which reads row.targetFolderUrn) sends them all to the company's WIP folder.
  function applyTargetToRows() {
    if (!state.data || !state.targetFolder) return;
    state.data.rows.forEach(r => {
      if (r.type === 'heading' || r.uploaded) return;
      r.targetFolderUrn = state.targetFolder.folderID;
      r.targetFolderName = state.targetFolder.folderPath;
    });
  }

  function resetTidpView() {
    state.isFramework = false;
    state.frameworkBase = null;
    state.subProjects = [];
    state.subProject = null;
    state.company = null;
    state.companyCode = null;
    state.targetFolder = null;
    state.itemId = null;
    state.loadedEtag = null;
    state.data = null;
    showSubProjectRow(false);
    const sp = $('input_subproject');
    if (sp) { sp.innerHTML = '<option value="">Select a sub-project…</option>'; sp.disabled = true; }
    $('openTidpBtn').disabled = true;
    $('tidpSection').hidden = true;
  }

  // ---- load a TIDP (SharePoint + cache + conflict resolution) ----
  async function openTidp() {
    if (!state.projectId || !state.company) return;
    showLoading();
    setLoadingStep('meta', 'done');
    setLoadingStep('tidp', 'active');

    let sp = { found: false };
    state.spOnline = SharePoint.isConfigured(CONFIG.flows.tidpGet);
    if (state.spOnline) {
      try {
        sp = await SharePoint.getTidp(state.projectId, state.subProject ? state.subProject.urn : '', state.company);
      } catch (err) {
        state.spOnline = false;
        log('SharePoint unavailable — working from local cache only. ' + err.message, 'warn');
      }
    } else {
      log('SharePoint flow URLs not configured — working locally only (edits cached in this browser).', 'warn');
    }

    const cacheRec = await Cache.get(cacheKeyId(), state.company);
    const resolved = await resolveLoadState(sp, cacheRec);
    if (!resolved) { hideLoading(); return; } // user cancelled a conflict prompt

    state.data = resolved.data;
    state.itemId = resolved.itemId;
    state.loadedEtag = resolved.etag;

    // Ensure rows have ids (older data / hand-edited JSON).
    state.data.rows = (state.data.rows || []).map(r => r.id ? r : { ...Grid.newRow(), ...r });

    // Note: the "Exists in Forma" state (uploadSkipped) is intentionally KEPT on
    // reopen so it persists across reloads. Re-running Check & Upload refreshes it.

    applyTargetToRows();
    Grid.setRows(state.data.rows);
    Grid.render();
    $('tidpHeading').textContent = state.subProject
      ? `${state.projectName} — ${state.subProject.name} — ${state.company}`
      : `${state.projectName} — ${state.company}`;
    const tgt = $('targetFolderLabel');
    if (tgt) {
      tgt.textContent = state.targetFolder
        ? 'WIP target: ' + state.targetFolder.folderPath
        : 'No WIP folder for this company — upload disabled';
      tgt.className = 'target-label' + (state.targetFolder ? '' : ' target-label--warn');
    }
    $('tidpSection').hidden = false;
    adjustTableHeight();
    setSaveStatus(resolved.dirty ? 'Unsaved local changes' : 'Saved', resolved.dirty ? 'dirty' : 'saved');
    if (resolved.dirty) scheduleSave();

    setLoadingStep('tidp', 'done');
    hideLoading();
  }

  // Decide what data to open with. Returns { data, itemId, etag, dirty } or null
  // if the user cancelled a conflict prompt.
  async function resolveLoadState(sp, cacheRec) {
    const spFound = sp && sp.found;

    if (!cacheRec) {
      return spFound
        ? { data: sp.data, itemId: sp.itemId, etag: sp.etag, dirty: false }
        : { data: emptyData(state.projectId, state.company), itemId: null, etag: null, dirty: false };
    }

    // Cache exists.
    if (!cacheRec.dirty) {
      if (spFound && sp.etag !== cacheRec.loadedEtag) {
        return { data: sp.data, itemId: sp.itemId, etag: sp.etag, dirty: false };
      }
      return { data: cacheRec.data, itemId: cacheRec.itemId, etag: cacheRec.loadedEtag, dirty: false };
    }

    // Cache is dirty (unsaved local edits).
    const serverChanged = spFound && sp.etag !== cacheRec.loadedEtag;
    if (!serverChanged) {
      // No competing server change — keep the local draft and re-save.
      return {
        data: cacheRec.data,
        itemId: spFound ? sp.itemId : cacheRec.itemId,
        etag: spFound ? sp.etag : cacheRec.loadedEtag,
        dirty: true,
      };
    }

    // Genuine conflict: both local and server changed. Ask the user.
    const merged = await ConflictModal.resolve(cacheRec.data, sp.data);
    if (!merged) return null;
    return { data: merged, itemId: sp.itemId, etag: sp.etag, dirty: true };
  }

  // ---- editing + saving ----
  function onRowEdited() {
    if (!state.data) return;
    state.data.updatedAt = new Date().toISOString();
    Cache.markDirty(cacheKeyId(), state.company, state.data); // immediate crash safety
    setSaveStatus('Unsaved…', 'dirty');
    scheduleSave();
  }

  function scheduleSave() {
    clearTimeout(state.saveTimer);
    state.saveTimer = setTimeout(() => saveNow(false), 1500);
  }

  async function saveNow(manual) {
    if (!state.data) return;
    clearTimeout(state.saveTimer);
    applyTargetToRows();
    state.data.updatedAt = new Date().toISOString();
    state.data.updatedBy = userDetails ? userDetails.email : state.data.updatedBy;

    if (!state.spOnline) {
      await Cache.markDirty(cacheKeyId(), state.company, state.data);
      setSaveStatus('Saved locally (SharePoint not configured)', 'local');
      return;
    }

    setSaveStatus('Saving…', 'saving');
    try {
      const res = await SharePoint.upsertTidp({
        projectId: state.projectId,
        projectName: state.projectName,
        projectCode: state.data ? state.data.projectCode : null,
        subProject: state.subProject ? state.subProject.urn : '',
        subProjectName: state.subProject ? state.subProject.name : null,
        company: state.company,
        itemId: state.itemId,
        etag: state.loadedEtag,
        data: state.data,
      });
      if (res.conflict) {
        const merged = await ConflictModal.resolve(state.data, res.currentData);
        if (!merged) { setSaveStatus('Unsaved — conflict not resolved', 'dirty'); return; }
        state.data = merged;
        state.loadedEtag = res.currentEtag;
        Grid.setRows(state.data.rows);
        Grid.render();
        return saveNow(true); // retry with resolved data + fresh etag
      }
      state.itemId = res.itemId;
      state.loadedEtag = res.etag;
      await Cache.markSynced(cacheKeyId(), state.company, state.data, res.itemId, res.etag);
      setSaveStatus('Saved', 'saved');
    } catch (err) {
      await Cache.markDirty(cacheKeyId(), state.company, state.data);
      setSaveStatus('Unsaved — save failed (cached locally)', 'dirty');
      if (manual) log('Save failed: ' + err.message, 'error');
    }
  }

  // ---- validation + upload ----
  function runValidation() {
    const { errors, warnings } = Grid.validate();
    if (!Grid.getRows().length) { log('No rows to validate.', 'warn'); return false; }
    errors.forEach(m => log(m, 'error'));
    warnings.forEach(m => log(m, 'warn'));
    if (errors.length) {
      log(`Validation failed: ${errors.length} error(s), ${warnings.length} warning(s).`, 'error');
      return false;
    }
    log(`Validation passed${warnings.length ? ' with ' + warnings.length + ' warning(s)' : ' with no issues'}.`, warnings.length ? 'warn' : 'success');
    return true;
  }

  async function uploadToAcc() {
    if (!state.data) return;
    if (!state.targetFolder) {
      log('No WIP target folder for this company — cannot upload. Check the company has a WIP folder in ACC.', 'error');
      return;
    }
    applyTargetToRows();
    if (!runValidation()) return;
    const pendingCount = state.data.rows.filter(r => r.type !== 'heading' && r.uploaded !== true).length;
    if (!pendingCount) { log('Nothing to upload — all rows already uploaded.', 'info'); return; }

    $('uploadBtn').disabled = true;
    $('validateBtn').disabled = true;
    try {
      // 1. Check Forma for files that already exist in WIP / SHARED / SHARED_TO_CLIENT / PUBLISHED.
      const scanFolders = [];
      if (state.targetFolder) scanFolders.push({ name: state.targetFolder.folderPath, folderID: state.targetFolder.folderID });
      ((state.meta && state.meta.scanRoots) || []).forEach(sr => scanFolders.push({ name: sr.name, folderID: sr.folderID }));

      log('Checking Forma for existing files…', 'info');
      let existing = new Map();
      try {
        existing = await scanExistingFiles(state.projectId, scanFolders);
      } catch (err) {
        log('Existing-file check failed (' + err.message + ') — proceeding without it.', 'warn');
      }

      let dup = 0;
      state.data.rows.forEach(r => {
        if (r.type === 'heading' || r.uploaded === true) return;
        const base = buildFileName(r).toLowerCase();
        if (existing.has(base)) {
          r.uploadSkipped = true;
          r.uploadError = 'Already in Forma: ' + existing.get(base);
          dup++;
          log(`Skipping "${buildFileName(r)}" — already exists in ${existing.get(base)}.`, 'warn');
        } else {
          r.uploadSkipped = false;
          if (r.uploadError && r.uploadError.startsWith('Already in Forma')) r.uploadError = null;
        }
      });
      Grid.render();
      // Persist the freshly-checked "Exists" state so it survives a reload, even
      // when there's nothing new to upload.
      await saveNow(false);
      // Let the "Exists" greying paint before the blocking confirm dialog appears.
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));

      const toUpload = state.data.rows.filter(r => r.type !== 'heading' && r.uploaded !== true && !r.uploadSkipped).length;
      if (!toUpload) {
        log(dup ? `All ${dup} pending row(s) already exist in Forma — nothing to upload.` : 'Nothing to upload.', 'info');
        return;
      }
      if (!confirm(`Upload ${toUpload} row(s) to Forma${dup ? ` (${dup} skipped — already exist)` : ''}?`)) return;

      // 2. Upload the remainder (uploadRows skips headings + uploadSkipped rows).
      await Upload.uploadRows(state.data.rows, state.projectId, {
        log,
        onRowDone: async () => {
          Grid.render();
          await Cache.markDirty(cacheKeyId(), state.company, state.data);
        },
      });
      await saveNow(true); // persist upload tracking to SharePoint
      Grid.render();
    } finally {
      $('uploadBtn').disabled = false;
      $('validateBtn').disabled = false;
    }
  }

  return { boot, _state: state };
})();

document.addEventListener('DOMContentLoaded', () => { App.boot(); });
