/* McEnergy CRM — Azure / Microsoft 365 platform adapter
   Provides the same small API the app used inside Claude (window.claude.use: user, db, mcp, downloads),
   backed by Microsoft Entra ID sign-in (MSAL) + Microsoft Graph + one SharePoint list. */
(function () {
  'use strict';
  var CFG = window.MCE_CONFIG || {};
  var G = 'https://graph.microsoft.com/v1.0';
  var APP_SCOPES = ['User.Read', 'User.ReadBasic.All', 'Sites.ReadWrite.All', 'Mail.Send', 'Chat.Create', 'ChatMessage.Send'];
  var SETUP_SCOPES = ['User.Read', 'Sites.Manage.All'];
  var CHUNK = 50000, NCHUNK = 4, DATA_COLS = ['Data', 'Data2', 'Data3', 'Data4'];
  var LIST = CFG.listName || 'McECRM_Data';
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };

  var pca = null, account = null, scopes = APP_SCOPES, me = null, siteId = null, listId = null;
  var HOST = window.MCE_HOST = { email: '', name: '', oid: '', error: null,
    signOut: function () { if (pca) pca.logoutRedirect({ account: account, postLogoutRedirectUri: location.origin + location.pathname }); } };

  /* ---------- sign-in ---------- */
  var signedIn = null;
  function signIn(sc) {
    if (signedIn) return signedIn;
    scopes = sc || APP_SCOPES;
    signedIn = (async function () {
      if (!window.msal) throw cfgErr('ไม่พบไลบรารี MSAL (msal-browser.min.js)');
      if (!CFG.clientId || !CFG.tenantId) throw cfgErr('ยังไม่ได้ตั้งค่า clientId / tenantId ใน config.js');
      pca = new msal.PublicClientApplication({
        auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenantId, redirectUri: location.origin + location.pathname, navigateToLoginRequestUrl: true },
        cache: { cacheLocation: 'localStorage' }
      });
      await pca.initialize();
      var res = await pca.handleRedirectPromise();
      account = (res && res.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
      if (!account) { await pca.loginRedirect({ scopes: scopes, prompt: 'select_account' }); return new Promise(function () {}); }
      pca.setActiveAccount(account);
      me = await gfetch('/me?$select=id,displayName,mail,userPrincipalName');
      HOST.email = String(me.mail || me.userPrincipalName || '').toLowerCase();
      HOST.name = me.displayName || ''; HOST.oid = me.id;
      return me;
    })();
    return signedIn;
  }
  function cfgErr(m) { var e = new Error(m); e.code = 'config'; return e; }
  async function token() {
    try { return (await pca.acquireTokenSilent({ scopes: scopes, account: account })).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|consent_required|login_required/.test(e.errorCode || '')) {
        await pca.acquireTokenRedirect({ scopes: scopes, account: account }); return new Promise(function () {});
      }
      throw e;
    }
  }
  async function gfetch(path, opt, tries) {
    opt = opt || {}; tries = tries || 0;
    var t = await token();
    var r = await fetch(path.indexOf('http') === 0 ? path : G + path, {
      method: opt.method || 'GET',
      headers: Object.assign({ Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' }, opt.headers || {}),
      body: opt.body ? JSON.stringify(opt.body) : undefined
    });
    if ((r.status === 429 || r.status === 503 || r.status === 504) && tries < 5) {
      await sleep((parseInt(r.headers.get('Retry-After'), 10) || Math.pow(2, tries)) * 1000);
      return gfetch(path, opt, tries + 1);
    }
    if (!r.ok) {
      var j = {}; try { j = await r.json(); } catch (x) {}
      var err = new Error((j.error && j.error.message) || ('HTTP ' + r.status));
      err.status = r.status; err.code = (j.error && j.error.code) || ('http_' + r.status); throw err;
    }
    if (r.status === 204 || r.status === 202) return null;
    var tx = await r.text(); return tx ? JSON.parse(tx) : null;
  }
  async function gbatch(reqs) { // up to 20 per call
    var out = [];
    for (var i = 0; i < reqs.length; i += 20) {
      var part = reqs.slice(i, i + 20).map(function (q, k) { return Object.assign({ id: String(k) }, q); });
      var r = await gfetch('/$batch', { method: 'POST', body: { requests: part } });
      var byId = {}; (r.responses || []).forEach(function (x) { byId[x.id] = x; });
      part.forEach(function (q) { out.push(byId[q.id] || { status: 500 }); });
    }
    return out;
  }
  async function resolveList() {
    if (listId) return;
    if (!CFG.siteHost || !CFG.sitePath) throw cfgErr('ยังไม่ได้ตั้งค่า siteHost / sitePath ใน config.js');
    var s = await gfetch('/sites/' + CFG.siteHost + ':' + CFG.sitePath + '?$select=id,webUrl');
    siteId = s.id;
    try { var l = await gfetch('/sites/' + siteId + '/lists/' + encodeURIComponent(LIST) + '?$select=id'); listId = l.id; }
    catch (e) { if (e.status === 404) { var x = new Error('ยังไม่มีรายการข้อมูล "' + LIST + '" บน SharePoint — ให้ผู้ดูแลเปิดหน้า setup.html เพื่อสร้าง'); x.code = 'no_list'; throw x; } throw e; }
  }
  var LP = function () { return '/sites/' + siteId + '/lists/' + listId; };
  var FSEL = 'fields($select=Title,Coll,DocId,' + DATA_COLS.join(',') + ')';

  /* ---------- document store (one SharePoint list, JSON in chunked text columns) ---------- */
  var cache = {}, itemOf = {}, keyOfItem = {}, modOf = {}, listeners = {}, deltaLink = null, pollMode = 'delta';
  function decode(f) { var s = DATA_COLS.map(function (c) { return f[c] || ''; }).join(''); try { return JSON.parse(s); } catch (e) { return null; } }
  function encode(obj) {
    var s = JSON.stringify(obj); if (s.length > CHUNK * NCHUNK) { var e = new Error('เอกสารใหญ่เกินไป'); e.code = 'too_large'; throw e; }
    var f = {}; DATA_COLS.forEach(function (c, i) { f[c] = s.slice(i * CHUNK, (i + 1) * CHUNK) || null; }); return f;
  }
  function take(it) {
    var f = it.fields || {}; if (!f.Coll || !f.DocId) return null;
    var key = f.Coll + '/' + f.DocId, mod = it.lastModifiedDateTime || '';
    if (itemOf[key] && itemOf[key] !== it.id && modOf[key] && modOf[key] > mod) return null; // duplicate: keep newest
    var d = decode(f); if (!d) return null;
    itemOf[key] = it.id; keyOfItem[it.id] = key; modOf[key] = mod;
    (cache[f.Coll] = cache[f.Coll] || {})[f.DocId] = d; return f.Coll;
  }
  function emit(colls) {
    colls.forEach(function (c) {
      (listeners[c] || []).forEach(function (cb) {
        var o = cache[c] || {};
        cb({ docs: Object.keys(o).map(function (id) { return { id: id, data: function () { return o[id]; } }; }), metadata: { fromCache: false } });
      });
    });
  }
  async function loadAll() {
    var nc = {}, url = LP() + '/items?$top=500&$expand=' + FSEL;
    cache = {}; itemOf = {}; keyOfItem = {}; modOf = {};
    while (url) { var r = await gfetch(url); (r.value || []).forEach(function (it) { var c = take(it); if (c) nc[c] = 1; }); url = r['@odata.nextLink']; }
    return Object.keys(nc);
  }
  async function initDelta() {
    try { var url = LP() + '/items/delta'; while (url) { var r = await gfetch(url); url = r['@odata.nextLink']; if (r['@odata.deltaLink']) deltaLink = r['@odata.deltaLink']; } }
    catch (e) { pollMode = 'full'; }
  }
  async function poll() {
    try {
      var changed = {};
      if (pollMode === 'delta' && deltaLink) {
        var url = deltaLink, ids = [];
        while (url) {
          var r = await gfetch(url);
          (r.value || []).forEach(function (it) {
            if (it.deleted) { var k = keyOfItem[it.id]; if (k) { var p = k.split('/'); if (cache[p[0]]) delete cache[p[0]][p[1]]; delete itemOf[k]; delete keyOfItem[it.id]; changed[p[0]] = 1; } }
            else ids.push(it.id);
          });
          url = r['@odata.nextLink']; if (r['@odata.deltaLink']) deltaLink = r['@odata.deltaLink'];
        }
        var res = await gbatch(ids.map(function (id) { return { method: 'GET', url: LP().replace(/^\//, '/') + '/items/' + id + '?$expand=' + FSEL }; }));
        res.forEach(function (x) { if (x.status === 200 && x.body) { var c = take(x.body); if (c) changed[c] = 1; } });
      } else {
        var before = JSON.stringify(cache); (await loadAll());
        if (JSON.stringify(cache) !== before) Object.keys(listeners).forEach(function (c) { changed[c] = 1; });
      }
      var ch = Object.keys(changed); if (ch.length) emit(ch);
    } catch (e) { if (e.status === 410) { deltaLink = null; await initDelta(); } else console.warn('poll', e); }
    setTimeout(poll, pollMode === 'delta' ? (CFG.pollSeconds || 10) * 1000 : 30000);
  }
  // simple concurrency limit for writes
  var active = 0, queue = [];
  function limit(fn) { return new Promise(function (res, rej) { queue.push([fn, res, rej]); pump(); }); }
  function pump() { while (active < 4 && queue.length) { var q = queue.shift(); active++; q[0]().then(q[1], q[2]).finally(function () { active--; pump(); }); } }
  function writeDoc(coll, id, data) {
    (cache[coll] = cache[coll] || {})[id] = data;
    var key = coll + '/' + id;
    return limit(async function () {
      var f = encode(data);
      if (itemOf[key]) {
        try { await gfetch(LP() + '/items/' + itemOf[key] + '/fields', { method: 'PATCH', body: f }); return; }
        catch (e) { if (e.status !== 404) throw e; delete itemOf[key]; }
      }
      var it = await gfetch(LP() + '/items', { method: 'POST', body: { fields: Object.assign({ Title: key, Coll: coll, DocId: id }, f) } });
      itemOf[key] = it.id; keyOfItem[it.id] = key; modOf[key] = it.lastModifiedDateTime || new Date().toISOString();
    });
  }
  function deleteDoc(coll, id) {
    var key = coll + '/' + id; if (cache[coll]) delete cache[coll][id];
    return limit(async function () { var iid = itemOf[key]; if (!iid) return; await gfetch(LP() + '/items/' + iid, { method: 'DELETE' }); delete itemOf[key]; delete keyOfItem[iid]; });
  }
  var dbReady = null;
  function db() {
    if (!dbReady) dbReady = (async function () {
      await signIn(APP_SCOPES); await resolveList(); await loadAll(); await initDelta(); setTimeout(poll, 8000);
      return {
        collection: function (c) {
          return {
            doc: function (id) { return { set: function (d) { return writeDoc(c, id, d); }, delete: function () { return deleteDoc(c, id); } }; },
            onSnapshot: function (cb) { (listeners[c] = listeners[c] || []).push(cb); setTimeout(function () { emit([c]); }, 0); return function () {}; }
          };
        }
      };
    })();
    return dbReady;
  }

  /* ---------- Outlook / Teams via Microsoft Graph (same tool names the app already calls) ---------- */
  function toolErr(e) { var x = new Error(e && e.message || 'error'); x.code = 'tool_error'; return x; }
  var mcp = {
    callTool: async function (server, tool, a) {
      try {
        a = a || {};
        if (tool === 'get_me') return { payload: await gfetch('/me?$select=id,displayName,mail,userPrincipalName') };
        if (tool === 'outlook_send_mail') {
          await gfetch('/me/sendMail', { method: 'POST', body: { saveToSentItems: true, message: {
            subject: a.subject || '', body: { contentType: a.bodyType === 'html' ? 'HTML' : 'Text', content: a.body || '' },
            toRecipients: [].concat(a.to || []).map(function (x) { return { emailAddress: { address: x } }; }) } } });
          return { payload: { ok: true } };
        }
        if (tool === 'teams_create_chat') {
          var mem = [HOST.oid].concat(a.members || []).map(function (u) { return { '@odata.type': '#microsoft.graph.aadUserConversationMember', roles: ['owner'], 'user@odata.bind': G + "/users('" + u + "')" }; });
          var c = await gfetch('/chats', { method: 'POST', body: { chatType: 'oneOnOne', members: mem } });
          return { payload: { id: c.id } };
        }
        if (tool === 'teams_send_chat_message') {
          await gfetch('/chats/' + encodeURIComponent(a.chatId) + '/messages', { method: 'POST', body: { body: { contentType: a.bodyType === 'html' ? 'html' : 'text', content: a.body || '' } } });
          return { payload: { ok: true } };
        }
        throw new Error('unsupported tool ' + tool);
      } catch (e) { throw toolErr(e); }
    }
  };
  var downloads = {
    save: async function (o) {
      var blob = o.data instanceof Blob ? o.data : new Blob([o.data], { type: o.mimeType || 'application/octet-stream' });
      var u = URL.createObjectURL(blob), el = document.createElement('a'); el.href = u; el.download = o.filename || 'download'; document.body.appendChild(el); el.click();
      setTimeout(function () { URL.revokeObjectURL(u); el.remove(); }, 1500);
    }
  };

  window.claude = {
    use: async function (name) {
      try {
        if (name === 'user') { await signIn(APP_SCOPES); return { id: async function () { return 'aad:' + HOST.oid; }, can: async function () { return true; } }; }
        if (name === 'db') return await db();
        if (name === 'mcp') { await signIn(APP_SCOPES); return mcp; }
        if (name === 'downloads') return downloads;
      } catch (e) { HOST.error = e; throw e; }
      var x = new Error('not available'); x.code = 'not_available'; throw x;
    }
  };

  /* ---------- for setup.html ---------- */
  window.MCE_SETUP = {
    signIn: function () { return signIn(SETUP_SCOPES); },
    status: async function () {
      var s = await gfetch('/sites/' + CFG.siteHost + ':' + CFG.sitePath + '?$select=id,webUrl,displayName'); siteId = s.id;
      try { var l = await gfetch('/sites/' + siteId + '/lists/' + encodeURIComponent(LIST) + '?$select=id,webUrl'); return { site: s, list: l }; }
      catch (e) { if (e.status === 404) return { site: s, list: null }; throw e; }
    },
    createList: async function () {
      var cols = [{ name: 'Coll', text: {} }, { name: 'DocId', text: {} }].concat(DATA_COLS.map(function (c) { return { name: c, text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } }; }));
      return gfetch('/sites/' + siteId + '/lists', { method: 'POST', body: { displayName: LIST, columns: cols, list: { template: 'genericList' } } });
    }
  };
})();
