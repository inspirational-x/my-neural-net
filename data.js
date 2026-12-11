/* =====================================================================================================
   DATA MODULE: every read and write of the Google Sheet goes through this file, and nothing else in the
   page knows about tabs, rows or columns.

   Until you connect it runs on SAMPLE rows kept in memory, laid out exactly like the Sheet (row 1 = headers).
   After sign-in the page calls Data.connect(getToken, spreadsheetId), where getToken returns a short-lived
   Google access token held in memory only. No passwords, secrets or tokens are stored here.
   ===================================================================================================== */
'use strict';
const Data = (() => {

  const CONFIG = {
    /* Which Sheet to use is not set here: you choose it with the Google file picker after signing in,
       and the page passes its ID to Data.connect(). */
    tabs: {items:'Sheet1', handoffs:'Handoff Log', approvals:'Approvals'},
    /* Each field is matched to the header text in row 1, so moving columns around in the Sheet is safe.
       Renaming a header is not: change it here too. */
    columns: {
      items: {name:'Name', type:'Type', parent:'Parent Project/Venture', stage:'Stage', priority:'Priority (1-5)',
        pct:'% Complete', next:'Next Action', opened:'Date Opened', due:'Due Date', place:'Place/Contact', notes:'Notes',
        links:'Links', by:'Added/Updated By', ai:'Primary AI', area:'Category', id:'Item ID', origin:'Origin'},
      handoffs: {date:'Date', itemName:'Item Name', from:'From', to:'To', message:'Message / What needs to happen',
        status:'Status', resolved:'Resolved Date', notes:'Notes', itemId:'Item ID', id:'Handoff ID'},
      approvals: {id:'Approval ID', date:'Date', itemId:'Item ID', itemName:'Item Name', askedBy:'Asked By',
        question:'Question', detail:'Detail', status:'Status', reply:"Whitney's Reply", answered:'Answered Date'}
    },
    /* Columns the dashboard can live without: if one is missing it reads as blank and is never written,
       instead of stopping the whole page. Every other column above must exist. */
    optional: {items:['origin'], handoffs:['id'], approvals:[]},
    /* Dropdown lists. Once connected they are read from the Sheet's own dropdown rules (row 2 of each column),
       so adding a value to a dropdown in the Sheet (a fifth Category, say) needs no code change.
       Until then, or if the rules cannot be read, this copy is used. It matches those rules as of 2026-12-10,
       except that venture names are placeholders: this file is published, and the real names come from the Sheet. */
    lists: {
      type: ['Project','Venture','Appointment','Task','Follow-up'],
      parent: ['Venture A','Venture B','Venture C','Venture D','Venture E','Venture F',
        'Venture G','Venture H','Venture I','Venture J','Venture K','Personal'],
      stage: ['Not started','In progress','Waiting','Almost done','Done'],
      priority: ['1','2','3','4','5'],
      by: ['Claude','ChatGPT','Whitney'],
      ai: ['Claude','ChatGPT'],
      area: ['Personal','Business','Creation','Work'],
      origin: ['Claude','ChatGPT','Both']
    },
    owner: 'Whitney'   /* every edit made on the dashboard is signed with this name in "Added/Updated By" */
  };

  /* ---------- format rules: % is a plain number 0-100, dates are YYYY-MM-DD, links one per line ---------- */
  const pad = n => String(n).padStart(2,'0');
  const today = (offset=0) => { const d = new Date(); d.setDate(d.getDate()+offset); return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`; };
  const text = v => v === undefined || v === null ? '' : String(v).trim();
  function toPct(v){
    const s = text(v).replace('%','');
    if (s === '') return null;
    const n = Number(s);
    return Number.isFinite(n) ? Math.min(100, Math.max(0, Math.round(n))) : null;
  }
  function toPriority(v){ const n = Math.round(Number(text(v))); return n >= 1 && n <= 5 ? n : 3; }
  /* Your date columns hold real dates. They normally arrive as 2026-12-09, but if a column loses its
     yyyy-mm-dd format they arrive as Google's day count (46365 = 2026-12-09) or in another layout. */
  function toDate(v){
    const s = text(v);
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    if (/^\d{5}(\.\d+)?$/.test(s)){                               /* day count since 1899-12-30 */
      const d = new Date(Date.UTC(1899,11,30) + Math.floor(Number(s))*864e5);
      return `${d.getUTCFullYear()}-${pad(d.getUTCMonth()+1)}-${pad(d.getUTCDate())}`;
    }
    const us = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);          /* 12/9/2026 */
    if (us) return `${us[3]}-${pad(us[1])}-${pad(us[2])}`;
    const any = s && !/^\d+$/.test(s) ? new Date(s) : null;         /* "Dec 9, 2026" and the like */
    if (any && !isNaN(any)) return `${any.getFullYear()}-${pad(any.getMonth()+1)}-${pad(any.getDate())}`;
    if (s) console.warn(`Not a date, ignored: "${s}"`);
    return '';
  }
  const toLinks = v => text(v).replace(/\r\n?/g,'\n').split('\n').map(l => l.trim()).filter(Boolean).join('\n');
  const READ = {
    items: {pct:toPct, priority:toPriority, opened:toDate, due:toDate, links:toLinks},
    handoffs: {date:toDate, resolved:toDate},
    approvals: {date:toDate, answered:toDate}
  };
  const DATES = new Set(['opened','due','date','resolved','answered']);
  /* What goes back into a cell: priority and % as numbers, dates as yyyy-mm-dd, everything else as text. */
  const cell = (field, value) => field === 'priority' ? Number(value)
    : field === 'pct' ? (value === null || value === '' ? '' : Number(value))
    : DATES.has(field) ? toDate(value) : text(value);

  /* ---------- rows <-> objects, matched by header ---------- */
  function headerMap(kind, header){
    const map = {};
    for (const [field, name] of Object.entries(CONFIG.columns[kind])){
      const i = header.findIndex(h => text(h).toLowerCase() === name.toLowerCase());
      if (i >= 0) map[field] = i;
      else if (!CONFIG.optional[kind].includes(field)) throw new Error(`The "${CONFIG.tabs[kind]}" tab has no "${name}" column.`);
    }
    return map;
  }
  function parse(kind, rows){
    if (!rows.length) return [];
    const map = headerMap(kind, rows[0]), fix = READ[kind];
    return rows.slice(1).filter(r => r.some(v => text(v))).map(r => {
      const o = Object.fromEntries(Object.keys(CONFIG.columns[kind]).map(f => [f, '']));
      for (const [field, i] of Object.entries(map)) o[field] = fix[field] ? fix[field](r[i]) : text(r[i]);
      return o;
    });
  }
  /* a whole row, plus which field sits in each column (the live backend needs it to write dates as dates) */
  function toRow(kind, header, obj){
    const map = headerMap(kind, header), row = Array(header.length).fill(''), fields = Array(header.length).fill('');
    for (const [field, i] of Object.entries(map)){ row[i] = cell(field, obj[field]); fields[i] = field; }
    return {row, fields};
  }

  /* ---------- backends: both offer the same four operations ---------- */
  const colName = i => { let s = ''; for (i++; i > 0; i = Math.floor((i-1)/26)) s = String.fromCharCode(65 + (i-1)%26) + s; return s; };

  /* In-memory copy of the Sheet for the preview. Writes change these rows and are gone after a reload.
     cells are [column, value, field]; the field name only matters to the live backend. */
  function SampleBackend(){
    const tabs = sampleTabs();
    return {
      mode: 'sample',
      readTab: async tab => tabs[tab].map(r => r.slice()),
      readTitle: async () => 'Sample data',
      writeCells: async (tab, rowNumber, cells) => { cells.forEach(([col, v]) => tabs[tab][rowNumber-1][col] = v); },
      appendRow: async (tab, {row}) => { tabs[tab].push(row.slice()); },
      readDropdowns: async () => null          /* the preview uses CONFIG.lists */
    };
  }

  /* The live Sheet, through the Google Sheets API, switched on by Data.connect() after sign-in.
     Values are sent as if typed (USER_ENTERED) so that dates land as real dates like the rest of your column,
     but every text value is sent with a leading apostrophe, which Sheets keeps as plain text: nothing the AIs
     or anyone else typed can turn into a formula, a number or a date. */
  const sheetValue = (field, v) => typeof v === 'number' ? v
    : v === '' ? '' : DATES.has(field) && /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : `'${v}`;
  function SheetsBackend(getToken, spreadsheetId){
    const base = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}`;
    const q = tab => `'${tab.replace(/'/g,"''")}'`;
    async function call(path, opts={}){
      const token = await getToken();
      const res = await fetch(base + path, {...opts, headers:{Authorization:`Bearer ${token}`, 'Content-Type':'application/json'}});
      if (!res.ok){
        let why = ''; try { why = (await res.json()).error?.message || ''; } catch(e) {}
        const err = new Error(res.status === 401 ? 'Your Google sign-in has expired. Reconnect to keep saving.'
          : `Google Sheets answered ${res.status}${why ? ': ' + why : ''}`);
        if (res.status === 401) err.auth = true;
        throw err;
      }
      return res.json();
    }
    const values = async range => (await call(`/values/${encodeURIComponent(range)}?valueRenderOption=FORMATTED_VALUE`)).values || [];
    return {
      mode: 'live',
      readTab: tab => values(q(tab)),
      readTitle: async () => (await call('?fields=properties.title')).properties.title,
      writeCells: (tab, rowNumber, cells) => call('/values:batchUpdate', {method:'POST', body:JSON.stringify({valueInputOption:'USER_ENTERED',
        data: cells.map(([col, v, field]) => ({range:`${q(tab)}!${colName(col)}${rowNumber}`, values:[[sheetValue(field, v)]]}))})}),
      appendRow: (tab, {row, fields}) => call(`/values/${encodeURIComponent(q(tab)+'!A1')}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
        {method:'POST', body:JSON.stringify({values:[row.map((v, i) => sheetValue(fields[i], v))]})}),
      /* the dropdown rule in row 2 of each column, as a list (or null where a column has no dropdown) */
      async readDropdowns(tab){
        const r = await call(`?ranges=${encodeURIComponent(q(tab)+'!2:2')}&fields=sheets.data.rowData.values.dataValidation`);
        const cells = r.sheets?.[0]?.data?.[0]?.rowData?.[0]?.values || [];
        return Promise.all(cells.map(async c => {
          const rule = c.dataValidation?.condition;
          if (rule?.type === 'ONE_OF_LIST') return rule.values.map(v => v.userEnteredValue);
          if (rule?.type === 'ONE_OF_RANGE') return (await values(rule.values[0].userEnteredValue.replace(/^=/,''))).flat().filter(Boolean);
          return null;
        }));
      }
    };
  }

  let backend = SampleBackend();

  /* Rows are found by their key at the moment of writing, so sorting or inserting rows in the Sheet never
     sends a change to the wrong row. */
  /* Only cells whose value really differs from what the Sheet holds now are sent; fields named in
     `always` (the "Added/Updated By" signature on item edits) are sent every time; fields named in
     `ifBlank` (Resolved Date) are only filled in where the Sheet's cell is still empty. */
  async function writeFields(kind, match, fields, always=[], ifBlank=[]){
    const tab = CONFIG.tabs[kind], all = await backend.readTab(tab);
    const map = headerMap(kind, all[0]);
    const found = parse(kind, all).map((o, i) => [o, i+2]).filter(([o]) => match(o));
    if (!found.length) throw new Error(`Could not find that row in "${tab}".`);
    for (const [now, n] of found){
      const cells = Object.entries(fields).filter(([f, v]) => f in map && !(ifBlank.includes(f) && text(now[f])) && (always.includes(f) || String(cell(f, now[f])) !== String(cell(f, v))))
        .map(([f, v]) => [map[f], cell(f, v), f]);
      if (cells.some(([, , f]) => !always.includes(f))) await backend.writeCells(tab, n, cells);
    }
  }
  /* label a save so a failure can say what did not reach the Sheet */
  const labelled = (what, promise) => promise.catch(e => { e.what = what; throw e; });
  async function append(kind, obj){
    const tab = CONFIG.tabs[kind], header = (await backend.readTab(tab))[0];
    await backend.appendRow(tab, toRow(kind, header, obj));
  }
  /* next ID in a series such as ITEM-024 or HO-004, from a fresh read so the number is current */
  async function nextId(kind, prefix, field='id'){
    const all = parse(kind, await backend.readTab(CONFIG.tabs[kind]));
    const re = new RegExp(`^${prefix}-(\\d+)$`);
    const top = Math.max(0, ...all.map(o => Number(o[field].match(re)?.[1] || 0)));
    return `${prefix}-${String(top+1).padStart(3,'0')}`;
  }

  /* ---------- what the page uses ---------- */
  return {
    get mode(){ return backend.mode; },
    owner: CONFIG.owner,

    /* Everything at once: items, handoff log, approvals, and the dropdown lists. */
    async load(){
      const [items, handoffs, approvals] = await Promise.all(['items','handoffs','approvals']
        .map(async k => parse(k, await backend.readTab(CONFIG.tabs[k]))));
      const lists = {...CONFIG.lists};
      const rules = await backend.readDropdowns(CONFIG.tabs.items);
      if (rules){
        const header = (await backend.readTab(CONFIG.tabs.items))[0], map = headerMap('items', header);
        for (const f of Object.keys(lists)) if (rules[map[f]]?.length) lists[f] = rules[map[f]];
      }
      return {items, handoffs, approvals, lists, title: await backend.readTitle()};
    },

    /* Save the named fields of an item, found by Item ID, and sign the row as Whitney. */
    saveItem(item, fields){
      item.by = CONFIG.owner;
      const changes = Object.fromEntries([...fields, 'by'].map(f => [f, item[f]]));
      return labelled(`${fields.join(' and ')} on “${item.name}”`, writeFields('items', o => o.id === item.id, changes, ['by']));
    },

    /* A new item takes the next Item ID after the highest one in the Sheet (ITEM-001, ITEM-002 ...).
       Venture may be blank. Primary AI and Origin default to Claude. */
    async addItem(fields){
      const id = await nextId('items', 'ITEM');
      const item = {stage:'Not started', pct:0, opened:today(), due:'', place:'', notes:'', links:'', parent:'', next:'',
        ai:'Claude', origin:'Claude', ...fields, id, by:CONFIG.owner};
      await append('items', item);
      return item;
    },

    /* Handoff Log: one row per note, with the next Handoff ID. "To" is who should pick it up next. */
    async addHandoff({itemId, itemName, from, to, message}){
      const entry = {date:today(), itemName, from, to, message, status:'Unread', resolved:'', notes:'', itemId,
        id: await nextId('handoffs', 'HO')};
      await append('handoffs', entry);
      return entry;
    },
    /* Sets Status to Read and, if the row has none yet, Resolved Date to today. Found by Handoff ID. A row the AIs left without an ID is recognised by its item, date, sender and
       message together instead. */
    markHandoffRead(entry){
      entry.status = 'Read'; entry.resolved ||= today();
      const match = entry.id ? o => o.id === entry.id
        : o => !o.id && o.itemId === entry.itemId && o.date === entry.date && o.from === entry.from && o.message === entry.message;
      return labelled(`marking a note on “${entry.itemName}” as read`, writeFields('handoffs', match, {status:'Read', resolved:today()}, [], ['resolved']));
    },

    /* Approvals: Approve, Decline or Ask a question fill in Status, Whitney's Reply and Answered Date.
       Changing an answer puts it back to Pending and clears those. */
    answerApproval(approval, status, reply=''){
      Object.assign(approval, {status, reply, answered: status === 'Pending' ? '' : today()});
      return labelled(`your answer on “${approval.itemName}”`, writeFields('approvals', o => o.id === approval.id, {status, reply:approval.reply, answered:approval.answered}));
    },

    /* After sign-in: getToken returns the in-memory access token, spreadsheetId is the file chosen in the picker.
       disconnect() goes back to sample rows, which are only ever kept in memory. */
    connect(getToken, spreadsheetId){ backend = SheetsBackend(getToken, spreadsheetId); },
    disconnect(){ backend = SampleBackend(); },

    today
  };

  /* ---------- sample rows for the preview, shaped exactly like the Sheet; dates are relative to today ---------- */
  function sampleTabs(){
    const d = n => n === null ? '' : today(n);
    const serial = n => { const t = new Date(); t.setDate(t.getDate()+n);              /* Google's day count for that date */
      return String(Math.round((Date.UTC(t.getFullYear(), t.getMonth(), t.getDate()) - Date.UTC(1899,11,30))/864e5)); };
    const items = [
      ['Pilot seminar for a local employer','Appointment','Venture A','In progress',5,60,'Confirm the room and send the one-page agenda',serial(-21),d(3),'Sample Credit Union, main branch','45-minute on-site session.\nBring printed handouts and the feedback cards.','One-page agenda: https://docs.google.com/document/d/example-agenda\nSlide deck: https://docs.google.com/presentation/d/example-deck\nFeedback form: https://example.com/feedback','Whitney','Claude','Business','ITEM-001','Claude'],
      ['Send follow-up to benefits broker','Follow-up','Venture D','Waiting',4,40,'Nudge for the plan comparison they promised',d(-18),d(-3),'Jordan (sample contact), 555-0142','Asked for a side-by-side of two plan designs. No reply yet.','Plan comparison draft: https://docs.google.com/spreadsheets/d/example-plans','Claude','Claude','Business','ITEM-002','Claude'],
      ['Memory layer for the assistant','Project','Venture C','In progress',5,35,'Decide how long conversation notes are kept',d(-40),d(19),'','Start small: one store, one retrieval rule. Revisit after a week of use.','Design notes: https://example.com/design-notes','Claude','Claude','Business','ITEM-003','Both'],
      ['Apply to operations lead role','Task','Venture I','Almost done',4,85,'Tailor the cover letter and submit',d(-6),d(1),'Example Health System','Resume is ready. Cover letter needs the second paragraph rewritten.','Job posting: https://example.com/posting\nResume: https://drive.google.com/file/d/example-resume','ChatGPT','ChatGPT','Personal','ITEM-004','ChatGPT'],
      ['Certification exam, module 4','Task','Venture J','In progress',3,50,'Finish the practice quiz and review misses',d(-30),d(12),'','Exam window opens next month.','Study guide: https://drive.google.com/file/d/example-guide','Whitney','Claude','Personal','ITEM-005','Claude'],
      ['Budget workbook template','Project','Venture G','Not started',2,0,'Sketch the five tabs the buyer will see',d(-9),'','','Keep it printable. One page per tab.','','Claude','ChatGPT','Business','ITEM-006','ChatGPT'],
      ['Course outline: Money Basics','Project','Venture B','In progress',3,25,'Draft lesson titles for weeks one and two',d(-14),d(30),'','Plain language. Each lesson ends with one action.','Outline: https://docs.google.com/document/d/example-outline','Claude','Claude','Business','ITEM-007','Both'],
      ['Venture intake scorecard','Venture','Venture E','Waiting',2,70,'Review scoring weights after trying them on two ideas',d(-25),d(9),'','Scores: demand, effort, fit, time to first dollar.','Scorecard: https://docs.google.com/spreadsheets/d/example-scorecard','Claude','Claude','Business','ITEM-008','Claude'],
      ['Dentist cleaning','Appointment','Personal','Not started',3,0,'Confirm the time the day before',d(-5),d(6),'Dental office (sample)','Bring the insurance card.','','Whitney','Claude','Personal','ITEM-009','Claude'],
      ['Renew car registration','Task','Personal','Not started',4,0,'Find the renewal notice and pay online',d(-8),d(10),'','','','Whitney','Claude','Personal','ITEM-010','Claude'],
      ['Accessory line mood board','Venture','Venture H','In progress',2,20,'Collect ten reference pieces',d(-11),'','','Still exploring. Not a committed venture yet.','','Claude','ChatGPT','Creation','ITEM-011','ChatGPT'],
      ['Chatbot idea: intake helper','Project','Venture F','Not started',1,0,'Write down three questions it should answer',d(-4),'','','Rough idea only.','','Claude','Claude','Creation','ITEM-012','Claude'],
      ['Renew web domain','Task','Venture A','Done',3,100,'Nothing left to do',d(-12),d(-5),'Registrar account','Auto-renew is now on.','','Whitney','Claude','Business','ITEM-013','Claude'],
      /* Work items, items with no venture yet, and items that started in ChatGPT */
      ['Quarterly claims report','Task','','In progress',4,30,'Pull the October numbers into the template',d(-7),d(4),'','Day-job report. The template is in the shared drive.','','Whitney','Claude','Work','ITEM-014','Claude'],
      ['Client callback list','Follow-up','','Waiting',3,'','Return the three calls left from Monday',d(-3),d(0),'','Names stay in the work system, not on this sheet.','','ChatGPT','ChatGPT','Work','ITEM-015','ChatGPT'],
      ['Team training notes','Task','','Not started',2,0,'Outline the five points to cover',d(-2),d(14),'','','','Claude','Claude','Work','ITEM-016','Both'],
      ['Podcast idea','Venture','','Not started',1,0,'None yet; in limbo',d(-60),'','','An idea only, not attached to a venture yet.','','Claude','ChatGPT','Creation','ITEM-017','ChatGPT'],
      ['Animated sticker set','Project','','In progress',2,'','Pick the final six stickers',d(-20),'','','Started in a ChatGPT chat.','','Claude','ChatGPT','Creation','ITEM-018','ChatGPT'],
      ['Home office reset','Task','','Not started',2,0,'Clear the desk and set up the second monitor',d(-1),d(5),'','','','Whitney','Claude','Personal','ITEM-019','Claude']
    ];
    const handoffs = [
      [d(-2),'Memory layer for the assistant','Claude','ChatGPT','I drafted two retention options: 30 days, or keep until deleted. Please stress-test both for privacy risk.','Read','','','ITEM-003','HO-001'],
      [d(-1),'Memory layer for the assistant','ChatGPT','Claude','The 30-day option is safer to start. Add a way to pin notes worth keeping.','Unread','','','ITEM-003','HO-002'],
      [d(0),'Budget workbook template','ChatGPT','Claude','Tab outline is ready. Claude, check that the wording is plain enough for first-time budgeters.','Unread','','','ITEM-006','HO-003']
    ];
    const approvals = [
      ['APR-001',d(-1),'ITEM-001','Pilot seminar for a local employer','Claude','May I send the one-page agenda to the contact?','Draft is ready. Nothing is sent until you approve.','Pending','',''],
      ['APR-002',d(-1),'ITEM-004','Apply to operations lead role','ChatGPT','Use the shorter second paragraph in the cover letter?','It cuts about 60 words and leads with team results.','Pending','',''],
      ['APR-003',d(0),'ITEM-006','Budget workbook template','Claude','May I create a draft spreadsheet in your Drive?','One new file with five tabs. No existing files change.','Pending','','']
    ];
    const head = kind => Object.values(CONFIG.columns[kind]);
    return {[CONFIG.tabs.items]:[head('items'), ...items], [CONFIG.tabs.handoffs]:[head('handoffs'), ...handoffs],
      [CONFIG.tabs.approvals]:[head('approvals'), ...approvals]};
  }
})();
