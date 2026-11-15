/**
 * gdrive-storage.js — Per-user Google Drive storage layer
 *
 * Replaces Apps Script API calls for users who sign in with Google and
 * choose "Create my garage". Each user's data lives in their own Google Drive:
 *
 *   My Drive/
 *     └── Garage Organizer/
 *           ├── garage_db  (Google Sheet — boxes, items, photos, config)
 *           └── Photos/
 *                 └── BOX_01/ … (image files)
 *
 * Public surface: GDriveDB.* — mirrors the Apps Script action names so
 * index.html can route to either backend with zero UI changes.
 *
 * OAuth scopes required:
 *   https://www.googleapis.com/auth/spreadsheets
 *   https://www.googleapis.com/auth/drive.file
 */

var GDriveDB = (function () {

  /* ── internals ──────────────────────────────────────────────── */
  var _token       = null;
  var _sheetId     = null;
  var _folderId    = null;
  var _adminEmail  = null;
  var _sheetMeta   = null;   // cached sheet ID → numeric sheetId map

  /* GO-39 — households. A user always has their own garage spreadsheet (_ownSheetId). When they
     join someone else's household, every read and write goes to that owner's spreadsheet instead
     (_sheetId), which the owner has shared with them in Google. Only the Sheets permission makes
     this possible: the app's Drive permission (drive.file) cannot see another person's files, so
     a member gets boxes and items but not the owner's photos (tested with two accounts,
     2026-11-14). The membership is remembered per signed-in address, so signing out and in
     again returns to the same household. */
  var _ownSheetId  = null;
  var _household   = null;   // { sheetId, owner, role: 'editor' | 'viewer' } when joined
  var HH_PREFIX    = 'GARAGE-';
  var HH_OWNER_ONLY = 'Only the household owner can do that.';

  function _hhKey() { return 'gdrive_household:' + String(_adminEmail || '').toLowerCase(); }
  function _hhLoad() {
    try {
      var h = JSON.parse(localStorage.getItem(_hhKey()) || 'null');
      return h && h.sheetId ? h : null;
    } catch (e) { return null; }
  }
  function _hhApply(h) {
    _household = h || null;
    _sheetId   = h ? h.sheetId : _ownSheetId;
    _sheetMeta = null;
    try {
      if (h) localStorage.setItem(_hhKey(), JSON.stringify(h)); else localStorage.removeItem(_hhKey());
    } catch (e) {}
  }
  function _same(a, b) { return String(a || '').trim().toLowerCase() === String(b || '').trim().toLowerCase(); }

  /* Read a range of any spreadsheet the user may open; never throws. */
  async function _valuesOf(sheetId, range) {
    try {
      var r = await fetch(SHEETS + '/' + sheetId + '/values/' + encodeURIComponent(range), { headers: auth() });
      if (r.status === 401) _checkExpiry(401);
      var d = await r.json().catch(function () { return {}; });
      return { status: r.status, values: d.values || [], message: d.error && d.error.message || '' };
    } catch (e) {
      if (e && e.message === 'TOKEN_EXPIRED') throw e;
      return { status: 0, values: [], message: String(e && e.message || e) };
    }
  }

  /* Members of a household: rows of the Members tab. A garage that never invited anyone has no
     such tab; Google answers 400 "Unable to parse range", which simply means "no members". */
  async function _membersOf(sheetId) {
    var res = await _valuesOf(sheetId, 'Members!A2:D200');
    res.members = res.values.filter(function (r) { return r[0]; }).map(function (r) {
      return { email: String(r[0]).trim(), role: r[1] === 'viewer' ? 'viewer' : 'editor', addedAt: r[2] || '' };
    });
    return res;
  }

  async function _ensureMembersTab() {
    var r = await fetch(SHEETS + '/' + _ownSheetId + ':batchUpdate', {
      method: 'POST', headers: json(),
      body: JSON.stringify({ requests: [{ addSheet: { properties: { title: 'Members' } } }] })
    });
    _checkExpiry(r.status);
    if (r.ok) {
      await fetch(SHEETS + '/' + _ownSheetId + '/values/' + encodeURIComponent('Members!A1') + '?valueInputOption=RAW',
        { method: 'PUT', headers: json(), body: JSON.stringify({ values: [['email', 'role', 'addedAt']] }) });
    } else {
      var d = await r.json().catch(function () { return {}; });
      if (!/already exists/i.test(d.error && d.error.message || '')) throw new Error(d.error && d.error.message || 'Could not prepare the member list');
    }
    _sheetMeta = null;
  }

  /* The owner's address, written into the spreadsheet so a member's phone can show whose
     household it is (a member cannot ask Drive who owns the file). */
  async function _writeOwner() {
    var rows = await sheetGet('Config!A2:B100');
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][0] === 'household_owner') {
        if (rows[i][1] !== _adminEmail) await sheetUpdate('Config!A' + (i + 2), [['household_owner', _adminEmail]]);
        return;
      }
    }
    await sheetAppend('Config', ['household_owner', _adminEmail]);
  }

  async function _permissions() {
    var r = await fetch(DRIVE + '/' + _ownSheetId + '/permissions?fields=permissions(id,emailAddress,role,type)', { headers: auth() });
    _checkExpiry(r.status);
    var d = await r.json().catch(function () { return {}; });
    if (!r.ok) throw new Error(d.error && d.error.message || 'Could not read who the garage is shared with');
    return d.permissions || [];
  }

  var SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets';
  var DRIVE  = 'https://www.googleapis.com/drive/v3/files';
  var UPLOAD = 'https://www.googleapis.com/upload/drive/v3/files';

  /* Column schemas for each tab (row 1 = header) */
  var SCHEMA = {
    Boxes:      ['name','color','location','tags','coverImage','createdAt'],
    Items:      ['id','box','name','desc','category','qty','dateAdded','lentTo','dueDate','lentContact','lentNotes'],
    Photos:     ['id','box','itemId','itemName','url','driveFileId','dateAdded'],
    GarageZone: ['id','name','desc','category','location','qty','dateAdded'],
    Config:     ['key','value']
  };

  function auth() { return { 'Authorization': 'Bearer ' + _token }; }
  function json() { return { 'Authorization': 'Bearer ' + _token, 'Content-Type': 'application/json' }; }

  /* ── token expiry sentinel ───────────────────────────────────── */
  function _checkExpiry(status) {
    if(status === 401) {
      // Token expired — clear and signal app to re-auth
      localStorage.removeItem('gdrive_token');
      localStorage.removeItem('gdrive_token_exp');
      if(typeof window !== 'undefined' && window.dispatchEvent)
        window.dispatchEvent(new CustomEvent('gdrive_token_expired'));
      throw new Error('TOKEN_EXPIRED');
    }
  }

  /* ── low-level Sheets helpers ───────────────────────────────── */
  async function sheetGet(range) {
    var r = await fetch(SHEETS + '/' + _sheetId + '/values/' + encodeURIComponent(range), { headers: auth() });
    _checkExpiry(r.status);
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Sheets read failed');
    return d.values || [];
  }

  async function sheetAppend(tab, row) {
    var r = await fetch(
      SHEETS + '/' + _sheetId + '/values/' + encodeURIComponent(tab + '!A1') +
      ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS',
      { method: 'POST', headers: json(), body: JSON.stringify({ values: [row] }) }
    );
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Sheets append failed');
    return d;
  }

  async function sheetUpdate(range, values) {
    var r = await fetch(
      SHEETS + '/' + _sheetId + '/values/' + encodeURIComponent(range) + '?valueInputOption=RAW',
      { method: 'PUT', headers: json(), body: JSON.stringify({ values: values }) }
    );
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Sheets update failed');
    return d;
  }

  async function sheetDeleteRow(tab, rowIndex /* 0-based, excluding header */) {
    var numericId = await _getNumericSheetId(tab);
    var r = await fetch(SHEETS + '/' + _sheetId + ':batchUpdate', {
      method: 'POST', headers: json(),
      body: JSON.stringify({ requests: [{ deleteDimension: {
        range: { sheetId: numericId, dimension: 'ROWS',
                 startIndex: rowIndex + 1,   // +1 skips header
                 endIndex:   rowIndex + 2 }
      }}]})
    });
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Sheets delete failed');
    return d;
  }

  async function _getNumericSheetId(tabName) {
    if (!_sheetMeta) {
      var r  = await fetch(SHEETS + '/' + _sheetId + '?fields=sheets.properties', { headers: auth() });
      var d  = await r.json();
      _sheetMeta = {};
      (d.sheets || []).forEach(function (s) {
        _sheetMeta[s.properties.title] = s.properties.sheetId;
      });
    }
    return _sheetMeta[tabName];
  }

  /* ── Drive helpers ──────────────────────────────────────────── */
  async function driveFind(q) {
    var r = await fetch(DRIVE + '?q=' + encodeURIComponent(q) + '&fields=files(id,name)', { headers: auth() });
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Drive list failed');
    return d.files || [];
  }

  async function driveCreate(meta) {
    var r = await fetch(DRIVE, { method: 'POST', headers: json(), body: JSON.stringify(meta) });
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Drive create failed');
    return d;
  }

  async function drivePatch(fileId, meta) {
    var r = await fetch(DRIVE + '/' + fileId + '?fields=id', { method: 'PATCH', headers: json(), body: JSON.stringify(meta) });
    var d = await r.json();
    if (!r.ok) throw new Error(d.error && d.error.message || 'Drive patch failed');
    return d;
  }

  /* Photos stay private (2026-11-12). Earlier versions shared every upload "anyone with the
     link" so <img> tags could load it; the app now reads pictures with the user's token instead.
     This removes that public link from a file; a 404 just means it was never shared. */
  async function driveUnshare(fileId) {
    try {
      await fetch(DRIVE + '/' + encodeURIComponent(fileId) + '/permissions/anyoneWithLink', {
        method: 'DELETE', headers: auth()
      });
    } catch (e) {}
  }

  /* Drive file id out of a stored "…uc?export=view&id=<id>" link. */
  function _driveIdFromUrl(url) {
    var m = /[?&]id=([^&]+)/.exec(String(url || ''));
    return m ? decodeURIComponent(m[1]) : '';
  }

  /* ── folder / spreadsheet bootstrap ────────────────────────── */
  async function _findOrCreateFolder() {
    var q = "name='Garage Organizer' and mimeType='application/vnd.google-apps.folder' and trashed=false";
    var files = await driveFind(q);
    if (files.length) return files[0].id;
    var f = await driveCreate({ name: 'Garage Organizer', mimeType: 'application/vnd.google-apps.folder' });
    return f.id;
  }

  async function _findOrCreateSheet(folderId) {
    var q = "name='garage_db' and mimeType='application/vnd.google-apps.spreadsheet'" +
            " and '" + folderId + "' in parents and trashed=false";
    var files = await driveFind(q);
    if (files.length) return files[0].id;
    return _createSheet(folderId);
  }

  async function _createSheet(folderId) {
    /* 1. Create spreadsheet with all tabs */
    var r = await fetch(SHEETS, {
      method: 'POST', headers: json(),
      body: JSON.stringify({
        properties: { title: 'garage_db' },
        sheets: Object.keys(SCHEMA).map(function (name, i) {
          return { properties: { title: name, index: i } };
        })
      })
    });
    var ss = await r.json();
    var ssId = ss.spreadsheetId;

    /* 2. Move into Garage Organizer folder */
    await fetch(DRIVE + '/' + ssId +
      '?addParents=' + folderId + '&removeParents=root&fields=id',
      { method: 'PATCH', headers: auth() }
    );

    /* 3. Write headers */
    var data = Object.entries(SCHEMA).map(function (e) {
      return { range: e[0] + '!A1', values: [e[1]] };
    });
    await fetch(SHEETS + '/' + ssId + '/values:batchUpdate', {
      method: 'POST', headers: json(),
      body: JSON.stringify({ valueInputOption: 'RAW', data: data })
    });

    return ssId;
  }

  /* ── sub-folder for box photos ──────────────────────────────── */
  async function _photoFolder(boxName) {
    var safe = boxName.replace(/[^a-zA-Z0-9_-]/g, '_');
    var q = "name='Photos_" + safe + "' and '" + _folderId + "' in parents" +
            " and mimeType='application/vnd.google-apps.folder' and trashed=false";
    var files = await driveFind(q);
    if (files.length) return files[0].id;
    var f = await driveCreate({
      name: 'Photos_' + safe,
      mimeType: 'application/vnd.google-apps.folder',
      parents: [_folderId]
    });
    return f.id;
  }

  /* ── base64 → Blob ──────────────────────────────────────────── */
  function _b64Blob(b64, mime) {
    var clean = b64.replace(/^data:[^;]+;base64,/, '');
    var bytes = atob(clean);
    var ab = new ArrayBuffer(bytes.length);
    var ia = new Uint8Array(ab);
    for (var i = 0; i < bytes.length; i++) ia[i] = bytes.charCodeAt(i);
    return new Blob([ab], { type: mime || 'image/jpeg' });
  }

  /* ── photo links in the shape the photo screens read (same as the Apps Script) ── */
  function _photoLinks(fileId) {
    return {
      fileId:   fileId,
      thumbUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400-h400-c',
      viewUrl:  'https://drive.google.com/file/d/' + fileId + '/view'
    };
  }

  /* The app's WebView cannot load drive.google.com image links (no Google cookies there), so
     read the picture with the user's token and hand the screen a local blob: URL instead. */
  var _photoBlobUrls = {};
  async function _photoBlobUrl(fileId) {
    if (_photoBlobUrls[fileId]) return _photoBlobUrls[fileId];
    try {
      var r = await fetch(DRIVE + '/' + encodeURIComponent(fileId) + '?alt=media', { headers: auth() });
      if (!r.ok) return null;
      var url = URL.createObjectURL(await r.blob());
      _photoBlobUrls[fileId] = url;
      return url;
    } catch (e) { return null; }
  }

  /* ── uid generator ──────────────────────────────────────────── */
  function _uid(prefix) {
    return (prefix || 'id') + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
  }

  /* ════════════════════════════════════════════════════════════════
     PUBLIC API
     ════════════════════════════════════════════════════════════════ */
  return {

    /* ── INIT ──────────────────────────────────────────────────── */

    /**
     * Called after the user authorizes Drive scopes.
     * Finds or creates the Drive folder + spreadsheet.
     */
    async init(accessToken, email) {
      _token      = accessToken;
      _adminEmail = email;
      _sheetMeta  = null;

      _folderId = await _findOrCreateFolder();
      _sheetId  = await _findOrCreateSheet(_folderId);
      _ownSheetId = _sheetId;
      _household  = null;

      /* persist for session restore */
      localStorage.setItem('gdrive_token',     _token);
      localStorage.setItem('gdrive_token_exp', String(Date.now() + 3500 * 1000));
      localStorage.setItem('gdrive_sheet_id',  _sheetId);
      localStorage.setItem('gdrive_folder_id', _folderId);
      localStorage.setItem('gdrive_email',     email || '');

      /* Back into the household this address had joined, if the owner still shares it. */
      var h = _hhLoad();
      if (h) {
        var res = await _membersOf(h.sheetId);
        var me = res.members.filter(function (m) { return _same(m.email, email); })[0];
        if (res.status === 200 && me) { h.role = me.role; _hhApply(h); }
        else if (res.status === 200 || res.status === 403 || res.status === 404 || res.status === 400) _hhApply(null);
        else _hhApply(h);   // offline or a passing error: keep the membership, the next read will tell
      }

      return { spreadsheetId: _sheetId, folderId: _folderId };
    },

    /** Restore from localStorage (between page loads) */
    restore() {
      _token    = localStorage.getItem('gdrive_token') || '';
      _sheetId  = localStorage.getItem('gdrive_sheet_id') || '';
      _folderId = localStorage.getItem('gdrive_folder_id') || '';
      _adminEmail = localStorage.getItem('gdrive_email') || '';
      _ownSheetId = _sheetId;
      _household  = _hhLoad();
      if (_household) _sheetId = _household.sheetId;
      var exp   = parseInt(localStorage.getItem('gdrive_token_exp') || '0', 10);
      return !!(_token && _sheetId && Date.now() < exp);
    },

    /** A renewed access token for the same account (GO-34). */
    setToken(token) {
      _token = token;
      localStorage.setItem('gdrive_token',     token);
      localStorage.setItem('gdrive_token_exp', String(Date.now() + 3500 * 1000));
    },

    clear() {
      ['gdrive_token','gdrive_token_exp','gdrive_sheet_id','gdrive_folder_id','gdrive_email']
        .forEach(function (k) { localStorage.removeItem(k); });
      _token = _sheetId = _folderId = _adminEmail = _ownSheetId = _household = null;
    },

    /* ── ACCESS / USERS ────────────────────────────────────────── */

    /** The signed-in user is admin of their own garage; in a household they joined, a member. */
    async checkAccess(email) {
      return _household ? { access: 'viewer', household: true, role: _household.role } : { access: 'admin' };
    },

    /* ── HOUSEHOLD (GO-39) ─────────────────────────────────────── */

    /** Where this user stands: owner (with code and member list) or member (with owner and role). */
    async householdStatus() {
      if (_household) return { joined: true, owner: _household.owner || '', role: _household.role };
      var res = await _membersOf(_ownSheetId);
      return { joined: false, code: HH_PREFIX + _ownSheetId, members: res.members };
    },

    /** Owner: share the garage spreadsheet with one Google address and list them as a member. */
    async inviteMember(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var email = String(params && params.email || '').trim().toLowerCase();
      var role  = params && params.role === 'viewer' ? 'viewer' : 'editor';
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { success: false, error: 'Enter a full email address.' };
      if (_same(email, _adminEmail)) return { success: false, error: 'That is your own address.' };

      await _ensureMembersTab();
      var existing = (await _membersOf(_ownSheetId)).members;
      var limit = params && params.limit;
      var already = existing.filter(function (m) { return _same(m.email, email); })[0];
      if (!already && limit != null && existing.length >= limit) {
        return { success: false, limitReached: true, error: limit > 0
          ? 'Your household is full. The Family plan covers ' + (limit + 1) + ' people, you included.'
          : 'Sharing is part of the Family plan.' };
      }

      /* A second invitation for the same address replaces the first (this is how a role changes). */
      if (already) await this.removeMember({ email: email });

      var r = await fetch(DRIVE + '/' + _ownSheetId + '/permissions?sendNotificationEmail=false', {
        method: 'POST', headers: json(),
        body: JSON.stringify({ type: 'user', role: role === 'viewer' ? 'reader' : 'writer', emailAddress: email })
      });
      _checkExpiry(r.status);
      if (!r.ok) {
        var d = await r.json().catch(function () { return {}; });
        var msg = d.error && d.error.message || '';
        return { success: false, error: /not.*google account|invalid.*email|no google account/i.test(msg) || r.status === 400
          ? 'Google could not share with that address. Household members need a Google account.'
          : (msg || 'Google could not share the garage.') };
      }
      await sheetAppend('Members', [email, role, new Date().toISOString()]);
      await _writeOwner();
      return { success: true, code: HH_PREFIX + _ownSheetId, email: email, role: role };
    },

    /** Owner: stop sharing with one address and take them off the member list. */
    async removeMember(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var email = String(params && params.email || '').trim().toLowerCase();
      var perms = await _permissions();
      var perm = perms.filter(function (p) { return p.type === 'user' && p.role !== 'owner' && _same(p.emailAddress, email); })[0];
      if (perm) {
        var r = await fetch(DRIVE + '/' + _ownSheetId + '/permissions/' + encodeURIComponent(perm.id), { method: 'DELETE', headers: auth() });
        _checkExpiry(r.status);
        if (!r.ok && r.status !== 404) return { success: false, error: 'Google could not stop sharing. Try again.' };
      }
      var rows = (await _valuesOf(_ownSheetId, 'Members!A2:A200')).values;
      for (var i = rows.length - 1; i >= 0; i--) {
        if (_same(rows[i][0], email)) await sheetDeleteRow('Members', i);
      }
      return { success: true };
    },

    /** Member: switch to the household whose code this is, if its owner has shared it with us. */
    async joinHousehold(params) {
      var raw = String(params && params.code || '').trim();
      var id  = raw.replace(new RegExp('^' + HH_PREFIX, 'i'), '').replace(/\s+/g, '');
      if (!/^[A-Za-z0-9_-]{20,80}$/.test(id)) return { success: false, error: 'That does not look like a household code.' };
      if (id === _ownSheetId) return { success: false, error: 'That is the code of your own garage.' };

      var res = await _membersOf(id);
      if (res.status === 403 || res.status === 404) {
        return { success: false, error: 'That household has not been shared with ' + _adminEmail + '. Ask its owner to invite this exact address.' };
      }
      if (res.status !== 200) return { success: false, error: 'Could not open that household. Check the code and your connection.' };
      var me = res.members.filter(function (m) { return _same(m.email, _adminEmail); })[0];
      if (!me) return { success: false, error: 'You are not on that household\'s member list. Ask its owner to invite ' + _adminEmail + '.' };

      var cfg = await _valuesOf(id, 'Config!A2:B100');
      var ownerRow = cfg.values.filter(function (r) { return r[0] === 'household_owner'; })[0];
      _hhApply({ sheetId: id, owner: ownerRow ? ownerRow[1] : '', role: me.role });
      return { success: true, owner: _household.owner, role: _household.role };
    },

    /** Member: go back to one's own garage. Nothing is deleted on either side. */
    async leaveHousehold() {
      _hhApply(null);
      return { success: true };
    },

    /* ── BOXES ─────────────────────────────────────────────────── */

    async getAllBoxes() {
      var [boxRows, itemRows] = await Promise.all([
        sheetGet('Boxes!A2:F2000'),
        sheetGet('Items!B2:B2000')
      ]);
      // count items per box name
      var counts = {};
      itemRows.forEach(function(r){ if(r[0]) counts[r[0]] = (counts[r[0]]||0) + 1; });
      var boxes = boxRows.filter(function (r) { return r[0]; }).map(function (r) {
        return {
          name: r[0] || '', color: r[1] || '#f97316',
          location: r[2] || '',
          tags: (r[3] || '').split(',').filter(Boolean),
          coverImage: r[4] || '', createdAt: r[5] || '',
          itemCount: counts[r[0]] || 0
        };
      });
      return { boxes: boxes };
    },

    async addBox(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var name = params.name || params.box || '';
      await sheetAppend('Boxes', [
        name, params.color || '#f97316', params.location || '',
        (params.tags || []).join(','), '', new Date().toISOString()
      ]);
      return { success: true };
    },

    async deleteBox(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var rows = await sheetGet('Boxes!A2:A2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.box) {
          await sheetDeleteRow('Boxes', i);
          return { success: true };
        }
      }
      return { success: false, error: 'Box not found' };
    },

    async renameBox(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var oldName = params.box, newName = params.newName;
      var rows = await sheetGet('Boxes!A2:F2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === oldName) {
          var r = rows[i];
          await sheetUpdate('Boxes!A' + (i + 2), [[newName, r[1], r[2], r[3], r[4], r[5]]]);
          break;
        }
      }
      /* update items */
      var items = await sheetGet('Items!A2:K2000');
      for (var j = 0; j < items.length; j++) {
        if (items[j][1] === oldName) {
          items[j][1] = newName;
          await sheetUpdate('Items!A' + (j + 2), [items[j]]);
        }
      }
      return { success: true, newName: newName };
    },

    async setBoxColor(params) {
      var rows = await sheetGet('Boxes!A2:F2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.box) {
          var r = rows[i];
          await sheetUpdate('Boxes!A' + (i + 2), [[r[0], params.color, r[2], r[3], r[4], r[5]]]);
          return { success: true };
        }
      }
      return { success: false };
    },

    async setBoxImage(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      /* Store cover photo: upload to Drive, save URL in Boxes tab */
      var folderId = await _photoFolder(params.box);
      var blob     = _b64Blob(params.image, params.mimeType || 'image/jpeg');
      var fname    = 'cover_' + params.box + '.jpg';

      var form = new FormData();
      form.append('metadata', new Blob([JSON.stringify({ name: fname, parents: [folderId] })], { type: 'application/json' }));
      form.append('file', blob, fname);

      var r = await fetch(UPLOAD + '?uploadType=multipart&fields=id', {
        method: 'POST', headers: { 'Authorization': 'Bearer ' + _token }, body: form
      });
      var f = await r.json();
      var url = 'https://drive.google.com/uc?export=view&id=' + f.id;

      /* write cover URL into Boxes tab */
      var rows = await sheetGet('Boxes!A2:F2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.box) {
          var row = rows[i];
          await sheetUpdate('Boxes!A' + (i + 2), [[row[0], row[1], row[2], row[3], url, row[5]]]);
          return { success: true, url: url };
        }
      }
      return { success: false, error: 'Box not found' };
    },

    /** Once per spreadsheet: remove the public link from every photo an earlier version shared. */
    async makePhotosPrivate() {
      var flag = 'gdrive_photos_private_' + _sheetId;
      if (!_sheetId || localStorage.getItem(flag)) return { success: true, files: 0 };
      localStorage.setItem(flag, '1');
      try {
        var ids = {};
        (await sheetGet('Photos!A2:G2000')).forEach(function (r) { if (r[5]) ids[r[5]] = 1; });
        (await sheetGet('Boxes!A2:F2000')).forEach(function (r) {
          var id = _driveIdFromUrl(r[4]); if (id) ids[id] = 1;
        });
        var list = Object.keys(ids);
        for (var i = 0; i < list.length; i++) await driveUnshare(list[i]);
        return { success: true, files: list.length };
      } catch (e) {
        localStorage.removeItem(flag);
        return { success: false, error: e.message };
      }
    },

    async getBoxImages(params) {
      /* A member cannot open the owner's picture files, so there is nothing to show. */
      if (_household) return { images: {} };
      var rows = await sheetGet('Boxes!A2:F2000');
      var images = {};
      await Promise.all(rows.map(async function (r) {
        if (!r[0] || !r[4]) return;
        var id = _driveIdFromUrl(r[4]);
        images[r[0]] = (id && await _photoBlobUrl(id)) || r[4];
      }));
      this.makePhotosPrivate().catch(function () {});
      return { images: images };
    },

    /* ── ITEMS ─────────────────────────────────────────────────── */

    async getBoxContents(params) {
      var box  = params.box;
      var rows = await sheetGet('Items!A2:K2000');
      var items = rows.filter(function (r) { return r[1] === box; }).map(function (r) {
        return {
          id: r[0], box: r[1], name: r[2], desc: r[3] || '',
          category: r[4] || '', qty: r[5] || '1',
          dateAdded: r[6] || '', lentTo: r[7] || '',
          dueDate: r[8] || '', lentContact: r[9] || '', lentNotes: r[10] || ''
        };
      });
      return { items: items };
    },

    async addItem(params) {
      var id = _uid('item');
      await sheetAppend('Items', [
        id, params.box, params.name, params.desc || '',
        params.category || '', params.qty || '1',
        new Date().toISOString().slice(0, 10), '', '', '', ''
      ]);
      return { success: true, id: id };
    },

    async editItem(params) {
      var rows = await sheetGet('Items!A2:K2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.id) {
          var r = rows[i];
          await sheetUpdate('Items!A' + (i + 2), [[
            r[0], r[1],
            params.name        !== undefined ? params.name        : r[2],
            params.desc        !== undefined ? params.desc        : r[3],
            params.category    !== undefined ? params.category    : r[4],
            params.qty         !== undefined ? params.qty         : r[5],
            r[6],
            params.lentTo      !== undefined ? params.lentTo      : r[7],
            params.dueDate     !== undefined ? params.dueDate     : r[8],
            params.lentContact !== undefined ? params.lentContact : r[9],
            params.lentNotes   !== undefined ? params.lentNotes   : r[10]
          ]]);
          return { success: true };
        }
      }
      return { success: false, error: 'Item not found' };
    },

    async deleteItem(params) {
      var rows = await sheetGet('Items!A2:A2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.id) {
          await sheetDeleteRow('Items', i);
          return { success: true };
        }
      }
      return { success: false };
    },

    async markReturned(params) {
      return this.editItem({ id: params.id, lentTo: '', dueDate: '', lentContact: '', lentNotes: '' });
    },

    /* ── SEARCH ─────────────────────────────────────────────────── */

    async getAllItems(params) {
      var rows = await sheetGet('Items!A2:K2000');
      var items = rows.filter(function (r) { return r[0]; }).map(function (r) {
        return {
          id: r[0], box: r[1], name: r[2], desc: r[3] || '',
          category: r[4] || '', qty: r[5] || '1', dateAdded: r[6] || '',
          lentTo: r[7] || '', dueDate: r[8] || ''
        };
      });
      return { items: items };
    },

    async getLentItems(params) {
      var rows = await sheetGet('Items!A2:K2000');
      var lent = rows.filter(function (r) { return r[7]; }).map(function (r) {
        return {
          id: r[0], box: r[1], name: r[2],
          lentTo: r[7], dueDate: r[8] || '', lentContact: r[9] || '', lentNotes: r[10] || ''
        };
      });
      return { items: lent };
    },

    /* ── PHOTOS ─────────────────────────────────────────────────── */

    async uploadPhoto(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var folderId = await _photoFolder(params.box);
      var blob  = _b64Blob(params.image || params.base64, params.mimeType || 'image/jpeg');
      var fname = _uid('photo') + '.jpg';

      var form = new FormData();
      form.append('metadata', new Blob([JSON.stringify({ name: fname, parents: [folderId] })], { type: 'application/json' }));
      form.append('file', blob, fname);

      var r = await fetch(UPLOAD + '?uploadType=multipart&fields=id', {
        method: 'POST', headers: { 'Authorization': 'Bearer ' + _token }, body: form
      });
      var f = await r.json();
      var url = 'https://drive.google.com/uc?export=view&id=' + f.id;

      var photoId = _uid('ph');
      await sheetAppend('Photos', [
        photoId, params.box, params.itemId || '', params.itemName || '',
        url, f.id, new Date().toISOString().slice(0, 10)
      ]);
      return Object.assign({ success: true, url: url, id: photoId, fileName: fname }, _photoLinks(f.id));
    },

    async getPhotos(params) {
      if (_household) return { photos: [], ownerOnly: true };
      var rows = await sheetGet('Photos!A2:G2000');
      var photos = await Promise.all(rows
        .filter(function (r) {
          return r[1] === params.box && (!params.itemId || r[2] === params.itemId);
        })
        .map(async function (r) {
          var p = Object.assign(
            { id: r[0], box: r[1], itemId: r[2], itemName: r[3], url: r[4], driveFileId: r[5], dateAdded: r[6],
              fileName: r[3] || '', uploadedAt: r[6] || '' },
            _photoLinks(r[5]));
          var local = r[5] ? await _photoBlobUrl(r[5]) : null;
          if (local) { p.thumbUrl = local; p.viewUrl = local; }
          return p;
        }));
      return { photos: photos };
    },

    async deletePhoto(params) {
      if (_household) return { success: false, error: HH_OWNER_ONLY };
      var rows = await sheetGet('Photos!A2:F2000');
      for (var i = 0; i < rows.length; i++) {
        if ((params.id && rows[i][0] === params.id) || (params.fileId && rows[i][5] === params.fileId)) {
          await sheetDeleteRow('Photos', i);
          /* optionally delete the Drive file too */
          if (rows[i][5]) {
            fetch(DRIVE + '/' + rows[i][5], { method: 'DELETE', headers: auth() }).catch(function(){});
          }
          return { success: true };
        }
      }
      return { success: false };
    },

    /* ── GARAGE ZONE ─────────────────────────────────────────────── */

    async getGarageZone(params) {
      var rows = await sheetGet('GarageZone!A2:G2000');
      var items = rows.filter(function (r) { return r[0]; }).map(function (r) {
        // return both 'cat' and 'category' so any UI variant works
        return { id: r[0], name: r[1], desc: r[2] || '',
                 cat: r[3] || '', category: r[3] || '',
                 location: r[4] || '', qty: r[5] || '1', dateAdded: r[6] || '' };
      });
      return { items: items };
    },

    async addGarageZoneItem(params) {
      var id = _uid('gz');
      var cat = params.cat || params.category || '';
      await sheetAppend('GarageZone', [
        id, params.name, params.desc || '', cat,
        params.location || '', params.qty || '1',
        new Date().toISOString().slice(0, 10)
      ]);
      return { success: true, id: id };
    },

    // UI calls addGarageItem / editGarageItem (Apps Script naming)
    async addGarageItem(params)  { return this.addGarageZoneItem(params); },
    async editGarageItem(params) { return this.editGarageZoneItem(Object.assign({}, params, {id: params.itemId || params.id})); },

    async editGarageZoneItem(params) {
      var rows = await sheetGet('GarageZone!A2:G2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === (params.id || params.itemId)) {
          var r = rows[i];
          var cat = params.cat !== undefined ? params.cat : (params.category !== undefined ? params.category : r[3]);
          await sheetUpdate('GarageZone!A' + (i + 2), [[
            r[0],
            params.name     !== undefined ? params.name     : r[1],
            params.desc     !== undefined ? params.desc     : r[2],
            cat,
            params.location !== undefined ? params.location : r[4],
            params.qty      !== undefined ? params.qty      : r[5],
            r[6]
          ]]);
          return { success: true };
        }
      }
      return { success: false };
    },

    async deleteGarageZoneItem(params) {
      var rows = await sheetGet('GarageZone!A2:A2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.id) {
          await sheetDeleteRow('GarageZone', i);
          return { success: true };
        }
      }
      return { success: false };
    },

    /* ── CONFIG ──────────────────────────────────────────────────── */

    async getConfig(key) {
      var rows = await sheetGet('Config!A2:B100');
      var row = rows.find(function (r) { return r[0] === key; });
      return row ? row[1] : null;
    },

    async setConfig(key, value) {
      var rows = await sheetGet('Config!A2:B100');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === key) {
          await sheetUpdate('Config!A' + (i + 2), [[key, value]]);
          return { success: true };
        }
      }
      await sheetAppend('Config', [key, value]);
      return { success: true };
    },

    /* ── TAGS ────────────────────────────────────────────────────── */

    async getBoxTags(params) {
      var rows = await sheetGet('Boxes!A2:D2000');
      var tags = {};
      rows.forEach(function (r) {
        if (r[0] && r[3]) tags[r[0]] = r[3].split(',').filter(Boolean);
      });
      return { tags: tags };
    },

    async setBoxTags(params) {
      var rows = await sheetGet('Boxes!A2:F2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.box) {
          var r = rows[i];
          await sheetUpdate('Boxes!A' + (i + 2), [[r[0], r[1], r[2], (params.tags || []).join(','), r[4], r[5]]]);
          return { success: true };
        }
      }
      return { success: false };
    },

    /* ── BOX RECOVERY (backfill boxes missing from Boxes tab) ───── */
    async recoverOrphanBoxes() {
      if (_household) return { success: true };
      var [boxRows, itemRows] = await Promise.all([
        sheetGet('Boxes!A2:A2000'),
        sheetGet('Items!B2:B2000')
      ]);
      var existing = new Set(boxRows.map(function(r){ return r[0]; }).filter(Boolean));
      var seen = new Set();
      var toAdd = [];
      itemRows.forEach(function(r){
        var name = r[0];
        if(name && !existing.has(name) && !seen.has(name)){
          seen.add(name); toAdd.push(name);
        }
      });
      for(var i=0; i<toAdd.length; i++){
        await sheetAppend('Boxes',[toAdd[i],'#f97316','','','',new Date().toISOString()]);
      }
      return { recovered: toAdd.length, boxes: toAdd };
    },

    /* ── SEARCH ─────────────────────────────────────────────────── */
    async searchAllBoxes(params) {
      var q = (params.q || '').toLowerCase().trim();
      if (!q) return { results: [] };
      var rows = await sheetGet('Items!A2:K2000');
      var results = rows
        .filter(function(r) {
          return r[0] && (
            (r[2] || '').toLowerCase().indexOf(q) >= 0 ||
            (r[3] || '').toLowerCase().indexOf(q) >= 0 ||
            (r[4] || '').toLowerCase().indexOf(q) >= 0 ||
            (r[1] || '').toLowerCase().indexOf(q) >= 0
          );
        })
        .map(function(r) {
          return {
            id: r[0], box: r[1], name: r[2], desc: r[3] || '',
            category: r[4] || '', qty: r[5] || '1'
          };
        });
      return { results: results };
    },

    /* ── PHOTO COUNTS ───────────────────────────────────────────── */
    async getBoxPhotoCounts(params) {
      var rows = await sheetGet('Photos!A2:G2000');
      var counts = {};
      rows.forEach(function (r) {
        if (r[1] === (params && params.box) && r[2]) counts[r[2]] = (counts[r[2]] || 0) + 1;
      });
      return { counts: counts };
    },

    /* ── ACTIVITY (Drive mode builds from local data) ───────────────── */
    async getRecentActivity(params) { return { activity: [] }; },
    async getActivity(params)       { return { activity: [] }; },

    /* ── ACTION NAME ALIASES (UI uses Apps Script names) ────────── */
    // deleteItem alias
    async removeItem(params)      { return this.deleteItem(params); },
    // markReturned alias
    async returnItem(params)      { return this.markReturned(params); },
    // getPhotos alias
    async getItemPhotos(params)   { return this.getPhotos(params); },
    // getGarageZone alias
    async getGarageItems(params)  { return this.getGarageZone(params); },
    // deleteGarageZoneItem alias
    async removeGarageItem(params){ return this.deleteGarageZoneItem(params); },

    // lendItem — update item's lending fields
    async lendItem(params) {
      return this.editItem({
        id: params.id, lentTo: params.lentTo || '',
        dueDate: params.dueDate || '', lentContact: params.lentContact || '',
        lentNotes: params.lentNotes || ''
      });
    },

    // moveItem — change an item's box
    async moveItem(params) {
      var rows = await sheetGet('Items!A2:K2000');
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][0] === params.id) {
          var r = rows[i]; r[1] = params.newBox;
          await sheetUpdate('Items!A' + (i + 2), [r]);
          return { success: true };
        }
      }
      return { success: false, error: 'Item not found' };
    },

    /* ── ADMIN / PERMISSIONS (no-op in Drive mode) ───────────────── */
    async getPendingRequests()     { return { requests: [] }; },
    async approveRequest()         { return { success: true }; },
    async revokeAccess()           { return { success: true }; },
    async getUsers()               { return { users: [] }; },
    async requestAccess()          { return { success: true }; },
    /** A member who may edit can edit items in every box; box-level rights are the owner's. */
    async getMyBoxPerms() {
      if (!_household || _household.role !== 'editor') return { perms: [] };
      var rows = await sheetGet('Boxes!A2:A2000');
      return { perms: rows.filter(function (r) { return r[0]; }).map(function (r) { return { box: r[0] }; }) };
    },
    async submitAccessRequest()    { return { success: true }; },
    async approveUser()            { return { success: true }; },
    async denyUser()               { return { success: true }; },
    async sendLendReminder()       { return { success: true }; },
    async getApprovedUsers()       { return { users: [] }; },
    async getUserBoxPerms()        { return { perms: {} }; },
    async assignBoxCoOwner()       { return { success: true }; },
    async removeBoxCoOwner()       { return { success: true }; },
    async removeUser()             { return { success: true }; },

    /* ── SMART ADD / PHOTO ANALYSIS (Gemini Vision via Drive token) ── */
    async analyzePhoto(params) {
      try {
        var b64 = (params.image||'').replace(/^data:[^;]+;base64,/,'');
        var mime = params.mimeType || 'image/jpeg';
        // Use Gemini 1.5 Flash (free, fast) with the user's OAuth token
        // Key is server-side only — call the Vercel proxy instead of Gemini directly
        var GEMINI_PROXY = 'https://garage.selectitpro.com/api/gemini';
        var r = await fetch(GEMINI_PROXY, {
          method:'POST', headers:{'Content-Type':'application/json'},
          body: JSON.stringify({ image: params.image, mimeType: mime })
        });
        if(!r.ok) throw new Error('Gemini proxy error ' + r.status);
        var parsed = await r.json();
        if(parsed.error) throw new Error(parsed.error);
        return { success:true, name:parsed.name||'', desc:parsed.desc||'', category:parsed.category||'' };
      } catch(e) {
        return { success:false, error:'Could not analyze photo: '+(e.message||e) };
      }
    }

  }; // end return
})();

/* ════════════════════════════════════════════════════════════════════
   OneDrive storage layer stub (Phase 2 — Outlook / Microsoft sign-in)
   ════════════════════════════════════════════════════════════════════
   When a user signs in with Microsoft (MSAL.js), OneDriveDB mirrors
   the same public surface as GDriveDB but calls Microsoft Graph API
   and stores data in /Apps/GarageOrganizer/ in their OneDrive.

   Status: PLANNED — scaffold only.
*/
var OneDriveDB = (function () {

  /* ── internals ──────────────────────────────────────────────── */
  var _token  = null;
  var _email  = null;
  var _db     = null;   // full in-memory DB cache

  var GRAPH    = 'https://graph.microsoft.com/v1.0';
  var APP_PATH = '/me/drive/special/approot:/GarageOrganizer';

  /* GO-39 — households on OneDrive. The owner shares the app's own GarageOrganizer folder with a
     member's Microsoft address; the member's phone then reads and writes the owner's folder
     instead of its own. Microsoft only allows this when the app has been granted access to all
     of the user's files (Files.ReadWrite.All) — the app's normal permission reaches nothing but
     its own folder. The app asks for that wider permission only when someone starts or joins a
     household, says so on screen first, and still opens only the GarageOrganizer folder. */
  var _hh        = null;    // { driveId, itemId, owner, role } when working in someone else's garage
  var _loadedAt  = 0;
  var OD_PREFIX  = 'GARAGE-OD-';
  var OD_OWNER_ONLY = 'Only the household owner can do that.';
  var SHARED_MAX_AGE_MS = 4000;   // a shared garage is re-read at most this long after the last read

  function _same(a, b) { return String(a || '').trim().toLowerCase() === String(b || '').trim().toLowerCase(); }
  function _hhKey() { return 'onedrive_household:' + String(_email || '').toLowerCase(); }
  function _hhLoad() {
    try { var h = JSON.parse(localStorage.getItem(_hhKey()) || 'null'); return h && h.driveId && h.itemId ? h : null; }
    catch (e) { return null; }
  }
  function _hhApply(h) {
    _hh = h || null; _db = null; _loadedAt = 0;
    try { if (h) localStorage.setItem(_hhKey(), JSON.stringify(h)); else localStorage.removeItem(_hhKey()); } catch (e) {}
  }
  /* Where the garage lives: the user's own app folder, or the owner's shared folder. */
  function root()     { return _hh ? '/drives/' + _hh.driveId + '/items/' + _hh.itemId + ':' : APP_PATH; }
  function itemBase() { return _hh ? '/drives/' + _hh.driveId : '/me/drive'; }
  function _members() { return _db && _db.household && _db.household.members || []; }
  function _shared()  { return !!_hh || _members().length > 0; }
  function _norm(d) {
    d.boxes = d.boxes || []; d.items = d.items || []; d.photos = d.photos || [];
    d.garageZone = d.garageZone || []; d.config = d.config || {};
    return d;
  }

  function hdr()  { return { 'Authorization': 'Bearer ' + _token }; }
  function jhdr() { return { 'Authorization': 'Bearer ' + _token, 'Content-Type': 'application/json' }; }

  function _uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }

  function _checkExpiry(status) {
    if (status === 401) {
      localStorage.removeItem('onedrive_token');
      localStorage.removeItem('onedrive_token_exp');   // so the app knows it must renew
      if (typeof window !== 'undefined' && window.dispatchEvent)
        window.dispatchEvent(new CustomEvent('onedrive_token_expired'));
      throw new Error('TOKEN_EXPIRED');
    }
  }

  /* ── JSON database file ─────────────────────────────────────── */
  function emptyDb() {
    return { boxes: [], items: [], photos: [], garageZone: [], config: {} };
  }

  // Graph error bodies say why (e.g. the OneDrive itself is not set up yet); keep that detail.
  async function _why(r) {
    try { var j = await r.json(); return r.status + (j && j.error ? ' ' + (j.error.code || '') + ': ' + (j.error.message || '') : ''); }
    catch (e) { return String(r.status); }
  }

  // Asking for the app folder is what makes OneDrive create it on a first sign-in.
  async function ensureAppFolder() {
    // A Microsoft account that has never used OneDrive answers 503 "pending provisioning" (or 404)
    // while Microsoft creates the drive; that takes a few seconds, so wait and ask again.
    var r;
    for (var i = 0; i < 10; i++) {
      r = await fetch(GRAPH + '/me/drive/special/approot', { headers: hdr() });
      _checkExpiry(r.status);
      if (r.ok) return;
      if (r.status !== 503 && r.status !== 404) break;
      await new Promise(function (res) { setTimeout(res, db._retryWaitMs); });
    }
    if (r.status === 503 || r.status === 404)
      throw new Error('Microsoft is still setting up your OneDrive. Open onedrive.com once in a browser, then try again.');
    throw new Error('OneDrive app folder not available: ' + await _why(r));
  }

  async function loadDb() {
    /* A garage used by one person is read once. A shared one is re-read every few seconds, so
       each phone sees what the others changed and writes on top of fresh data. Two people saving
       within the same few seconds can still overwrite one another; the later save wins. */
    if (_db && !(_shared() && Date.now() - _loadedAt > SHARED_MAX_AGE_MS)) return _db;
    if (!_hh) await ensureAppFolder();
    var r = await fetch(GRAPH + root() + '/garage_db.json:/content', { headers: hdr() });
    if (r.status === 404 && !_hh) { _db = emptyDb(); _loadedAt = Date.now(); await saveDb(); return _db; }
    _checkExpiry(r.status);
    if (_hh && (r.status === 403 || r.status === 404)) {
      /* The owner stopped sharing: back to one's own garage. */
      _hhApply(null);
      return loadDb();
    }
    if (!r.ok) {
      if (_db) return _db;   // a passing network error must not blank a garage already on screen
      throw new Error('OneDrive read failed: ' + r.status);
    }
    _db = _norm(await r.json());
    _loadedAt = Date.now();
    return _db;
  }

  async function saveDb() {
    var r = await fetch(
      GRAPH + root() + '/garage_db.json:/content',
      { method: 'PUT', headers: jhdr(), body: JSON.stringify(_db) }
    );
    _checkExpiry(r.status);
    if (r.status === 403 && _hh) throw new Error('You can look at this household\'s garage but not change it.');
    if (!r.ok) throw new Error('OneDrive save failed: ' + await _why(r));
    _loadedAt = Date.now();
  }

  /* ── Photo file helpers ─────────────────────────────────────── */
  async function uploadFile(b64, mime, folder, fileName) {
    var clean = folder.replace(/[^a-zA-Z0-9_-]/g, '_');
    var path  = GRAPH + root() + '/Photos/' + clean + '/' + fileName + ':/content';
    var raw   = atob(b64.replace(/^data:[^;]+;base64,/, ''));
    var bytes = new Uint8Array(raw.length);
    for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
    var r = await fetch(path, {
      method: 'PUT',
      headers: { 'Authorization': 'Bearer ' + _token, 'Content-Type': mime || 'image/jpeg' },
      body: bytes
    });
    _checkExpiry(r.status);
    if (!r.ok) throw new Error('Photo upload failed: ' + r.status);
    return await r.json();  // { id, name, ... }
  }

  async function getDownloadUrl(fileId) {
    var r = await fetch(
      GRAPH + itemBase() + '/items/' + fileId + '?select=@microsoft.graph.downloadUrl',
      { headers: hdr() }
    );
    if (!r.ok) return null;
    var d = await r.json();
    return d['@microsoft.graph.downloadUrl'] || null;
  }

  /* ── Public surface (mirrors GDriveDB) ──────────────────────── */
  var db = {

    _retryWaitMs: 3000,   // pause between tries while a new OneDrive is being set up

    init: async function (token, email) {
      _token = token;
      _email = email;
      _db    = null;
      localStorage.setItem('onedrive_token',     token);
      localStorage.setItem('onedrive_token_exp', String(Date.now() + 3500 * 1000));
      localStorage.setItem('onedrive_email',     email || '');
      _hh = _hhLoad(); _loadedAt = 0;
      await loadDb();
      /* Still a member? The owner may have removed this address since last time. */
      if (_hh) {
        var me = _members().filter(function (m) { return _same(m.email, email); })[0];
        if (me) { _hh.role = me.role; _hhApply(_hh); } else { _hhApply(null); }
        await loadDb();
      }
      return { success: true };
    },

    restore: function () {
      _token = localStorage.getItem('onedrive_token') || '';
      var exp = parseInt(localStorage.getItem('onedrive_token_exp') || '0', 10);
      _email = localStorage.getItem('onedrive_email') || '';
      _db = null; _loadedAt = 0;
      _hh = _hhLoad();
      return !!(_token && Date.now() < exp);
    },

    /** A renewed access token for the same account (GO-34). */
    setToken: function (token) {
      _token = token;
      localStorage.setItem('onedrive_token',     token);
      localStorage.setItem('onedrive_token_exp', String(Date.now() + 3500 * 1000));
    },

    clear: function () {
      ['onedrive_token','onedrive_token_exp','onedrive_email','onedrive_refresh'].forEach(function (k) {
        localStorage.removeItem(k);
      });
      _token = null; _email = null; _db = null; _hh = null; _loadedAt = 0;
    },

    checkAccess: async function () {
      return _hh ? { access: 'viewer', household: true, role: _hh.role } : { access: 'admin' };
    },

    /* ── Household (GO-39) ─────────────────────────────────────── */

    householdStatus: async function () {
      if (_hh) return { joined: true, owner: _hh.owner || '', role: _hh.role };
      var d = await loadDb(), code = '';
      try {
        var r = await fetch(GRAPH + APP_PATH + '?select=id,parentReference', { headers: hdr() });
        _checkExpiry(r.status);
        if (r.ok) { var f = await r.json(); code = OD_PREFIX + f.parentReference.driveId + ':' + f.id; }
      } catch (e) { if (e && e.message === 'TOKEN_EXPIRED') throw e; }
      return { joined: false, code: code, members: _members().map(function (m) { return { email: m.email, role: m.role, addedAt: m.addedAt }; }) };
    },

    /** Owner: share the GarageOrganizer folder with one Microsoft address. Needs the wider permission. */
    inviteMember: async function (p) {
      if (_hh) return { success: false, error: OD_OWNER_ONLY };
      var email = String(p && p.email || '').trim().toLowerCase();
      var role  = p && p.role === 'viewer' ? 'viewer' : 'editor';
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { success: false, error: 'Enter a full email address.' };
      if (_same(email, _email)) return { success: false, error: 'That is your own address.' };
      var d = await loadDb();
      var existing = _members(), already = existing.filter(function (m) { return _same(m.email, email); })[0];
      if (!already && p && p.limit != null && existing.length >= p.limit) {
        return { success: false, limitReached: true, error: p.limit > 0
          ? 'Your household is full. The Family plan covers ' + (p.limit + 1) + ' people, you included.'
          : 'Sharing is part of the Family plan.' };
      }
      var fr = await fetch(GRAPH + APP_PATH + '?select=id,parentReference', { headers: hdr() });
      _checkExpiry(fr.status);
      if (!fr.ok) return { success: false, error: 'Could not find the garage folder in OneDrive.' };
      var folder = await fr.json();
      if (already) await db.removeMember({ email: email });

      var r = await fetch(GRAPH + '/me/drive/items/' + folder.id + '/invite', {
        method: 'POST', headers: jhdr(),
        body: JSON.stringify({ recipients: [{ email: email }], roles: [role === 'viewer' ? 'read' : 'write'],
                               requireSignIn: true, sendInvitation: false })
      });
      _checkExpiry(r.status);
      if (r.status === 403) return { success: false, needsAccess: true, error: 'Microsoft did not allow sharing. Household sharing needs the wider OneDrive permission.' };
      if (!r.ok) return { success: false, error: 'Microsoft could not share with that address. Household members need a Microsoft account.' };
      var out = await r.json().catch(function () { return {}; });
      var perm = out.value && out.value[0] || {};
      d = await loadDb();
      d.household = d.household || { owner: _email, members: [] };
      d.household.owner = _email;
      d.household.members = (d.household.members || []).filter(function (m) { return !_same(m.email, email); });
      d.household.members.push({ email: email, role: role, permId: perm.id || '', addedAt: new Date().toISOString() });
      await saveDb();
      return { success: true, code: OD_PREFIX + folder.parentReference.driveId + ':' + folder.id, email: email, role: role };
    },

    removeMember: async function (p) {
      if (_hh) return { success: false, error: OD_OWNER_ONLY };
      var email = String(p && p.email || '').trim().toLowerCase();
      var d = await loadDb();
      var m = _members().filter(function (x) { return _same(x.email, email); })[0];
      if (m && m.permId) {
        var fr = await fetch(GRAPH + APP_PATH + '?select=id', { headers: hdr() });
        _checkExpiry(fr.status);
        var folder = fr.ok ? await fr.json() : null;
        if (folder) {
          var r = await fetch(GRAPH + '/me/drive/items/' + folder.id + '/permissions/' + encodeURIComponent(m.permId), { method: 'DELETE', headers: hdr() });
          _checkExpiry(r.status);
          if (!r.ok && r.status !== 404) return { success: false, error: 'Microsoft could not stop sharing. Try again.' };
        }
      }
      if (d.household) d.household.members = (d.household.members || []).filter(function (x) { return !_same(x.email, email); });
      await saveDb();
      return { success: true };
    },

    /** Member: switch to the household whose code this is. Needs the wider permission. */
    joinHousehold: async function (p) {
      var raw = String(p && p.code || '').trim().replace(/\s+/g, '');
      var m = new RegExp('^(?:' + OD_PREFIX + ')?([A-Za-z0-9!_-]{6,80}):([A-Za-z0-9!_.-]{6,120})$', 'i').exec(raw);
      if (!m) return { success: false, error: 'That does not look like a OneDrive household code.' };
      var r = await fetch(GRAPH + '/drives/' + m[1] + '/items/' + m[2] + ':/garage_db.json:/content', { headers: hdr() });
      _checkExpiry(r.status);
      if (r.status === 403 || r.status === 404) {
        return { success: false, notShared: true, error: 'That household has not been shared with ' + _email + ', or the app does not have the wider OneDrive permission yet.' };
      }
      if (!r.ok) return { success: false, error: 'Could not open that household. Check the code and your connection.' };
      var their = _norm(await r.json());
      var list = their.household && their.household.members || [];
      if (_same(their.household && their.household.owner, _email)) return { success: false, error: 'That is the code of your own garage.' };
      var me = list.filter(function (x) { return _same(x.email, _email); })[0];
      if (!me) return { success: false, error: 'You are not on that household\'s member list. Ask its owner to invite ' + _email + '.' };
      _hhApply({ driveId: m[1], itemId: m[2], owner: their.household.owner || '', role: me.role });
      _db = their; _loadedAt = Date.now();
      return { success: true, owner: _hh.owner, role: _hh.role };
    },

    leaveHousehold: async function () { _hhApply(null); return { success: true }; },

    /* ── Boxes ─────────────────────────────────────────────────── */

    getAllBoxes: async function () {
      var d = await loadDb();
      // The dashboard shows "<n> items" per box and sums them, as the other stores provide.
      var counts = {};
      d.items.forEach(function (i) { counts[i.box] = (counts[i.box] || 0) + 1; });
      return { boxes: d.boxes.map(function (b) { return Object.assign({}, b, { itemCount: counts[b.name] || 0 }); }) };
    },

    addBox: async function (p) {
      if (_hh) return { success: false, error: OD_OWNER_ONLY };
      var d = await loadDb();
      var name = (p.name || '').trim();
      if (!name) return { success: false, error: 'Box name required' };
      if (d.boxes.find(function (b) { return b.name === name; }))
        return { success: false, error: 'Box already exists' };
      var box = { name: name, color: p.color||'', location: p.location||'', tags: p.tags||'', coverImage: '', createdAt: new Date().toISOString() };
      d.boxes.push(box);
      await saveDb();
      return { success: true, box: box };
    },

    deleteBox: async function (p) {
      if (_hh) return { success: false, error: OD_OWNER_ONLY };
      var d = await loadDb();
      var name = p.name || p.box || '';
      d.boxes      = d.boxes.filter(function (b) { return b.name !== name; });
      d.items      = d.items.filter(function (i) { return i.box  !== name; });
      d.photos     = d.photos.filter(function (x) { return x.box !== name; });
      await saveDb();
      return { success: true };
    },

    renameBox: async function (p) {
      if (_hh) return { success: false, error: OD_OWNER_ONLY };
      var d = await loadDb();
      var oldName = p.oldName || p.name || '';
      var newName = (p.newName || '').trim();
      if (!newName) return { success: false, error: 'New name required' };
      var box = d.boxes.find(function (b) { return b.name === oldName; });
      if (!box) return { success: false, error: 'Box not found' };
      box.name = newName;
      d.items.forEach(function (i)  { if (i.box === oldName) i.box = newName; });
      d.photos.forEach(function (x) { if (x.box === oldName) x.box = newName; });
      await saveDb();
      return { success: true };
    },

    setBoxColor: async function (p) {
      var d = await loadDb();
      var box = d.boxes.find(function (b) { return b.name === (p.name||p.box); });
      if (box) box.color = p.color || '';
      await saveDb();
      return { success: true };
    },

    setBoxImage: async function (p) {
      var d = await loadDb();
      var box = d.boxes.find(function (b) { return b.name === (p.box||p.name); });
      if (box && p.imageUrl) box.coverImage = p.imageUrl;
      await saveDb();
      return { success: true };
    },

    getBoxContents: async function (p) {
      var d = await loadDb();
      return { items: d.items.filter(function (i) { return i.box === (p.box||p.name||''); }) };
    },

    getBoxImages: async function (p) {
      var d = await loadDb();
      return { photos: d.photos.filter(function (x) { return x.box === (p.box||''); }) };
    },

    getBoxPhotoCounts: async function () {
      var d = await loadDb();
      var counts = {};
      d.photos.forEach(function (x) { if (x.itemId) counts[x.itemId] = (counts[x.itemId]||0) + 1; });
      return { counts: counts };
    },

    getBoxTags: async function (p) {
      var d = await loadDb();
      var box = d.boxes.find(function (b) { return b.name === (p.box||p.name); });
      return { tags: box ? (box.tags||'') : '' };
    },

    setBoxTags: async function (p) {
      var d = await loadDb();
      var box = d.boxes.find(function (b) { return b.name === (p.box||p.name); });
      if (box) box.tags = p.tags || '';
      await saveDb();
      return { success: true };
    },

    recoverOrphanBoxes: async function () { return { success: true }; },

    /* ── Items ─────────────────────────────────────────────────── */

    addItem: async function (p) {
      var d = await loadDb();
      var item = {
        id: _uid(), box: p.box||'', name: p.name||'',
        desc: p.desc||p.description||'', category: p.category||'',
        qty: p.qty||p.quantity||'1', dateAdded: new Date().toISOString(),
        lentTo: '', dueDate: '', lentContact: '', lentNotes: ''
      };
      d.items.push(item);
      await saveDb();
      return { success: true, id: item.id };
    },

    editItem: async function (p) {
      var d = await loadDb();
      var item = d.items.find(function (i) { return i.id === p.id; });
      if (!item) return { success: false, error: 'Item not found' };
      var fields = ['name','desc','category','qty','lentTo','dueDate','lentContact','lentNotes'];
      fields.forEach(function (k) { if (p[k] !== undefined) item[k] = p[k]; });
      if (p.description !== undefined) item.desc = p.description;
      if (p.quantity    !== undefined) item.qty  = p.quantity;
      await saveDb();
      return { success: true };
    },

    deleteItem: async function (p) {
      var d = await loadDb();
      d.items  = d.items.filter(function (i) { return i.id !== p.id; });
      d.photos = d.photos.filter(function (x) { return x.itemId !== p.id; });
      await saveDb();
      return { success: true };
    },

    removeItem: async function (p) { return db.deleteItem(p); },

    markReturned: async function (p) {
      return db.editItem(Object.assign({}, p, { lentTo:'', dueDate:'', lentContact:'', lentNotes:'' }));
    },
    returnItem: async function (p) { return db.markReturned(p); },
    lendItem:   async function (p) { return db.editItem(p); },

    moveItem: async function (p) {
      var d = await loadDb();
      var item = d.items.find(function (i) { return i.id === p.id; });
      if (item && p.toBox) item.box = p.toBox;
      await saveDb();
      return { success: true };
    },

    getAllItems: async function () {
      var d = await loadDb();
      return { items: d.items };
    },

    getLentItems: async function () {
      var d = await loadDb();
      return { items: d.items.filter(function (i) { return !!i.lentTo; }) };
    },

    /* ── Photos ─────────────────────────────────────────────────── */

    uploadPhoto: async function (p) {
      try {
        var b64     = p.imageData || p.image || p.base64 || '';
        var mime    = p.mimeType || 'image/jpeg';
        var box     = p.box || 'General';
        var itemId  = p.itemId || '';
        var fname   = _uid() + '.jpg';
        var meta    = await uploadFile(b64, mime, box, fname);
        var d       = await loadDb();
        var photo   = { id: _uid(), box: box, itemId: itemId, itemName: p.itemName||'', fileId: meta.id, dateAdded: new Date().toISOString() };
        d.photos.push(photo);
        var bx = d.boxes.find(function (b) { return b.name === box; });
        if (bx && !bx.coverImage) bx.coverImage = meta.id;
        await saveDb();
        return { success: true, photoId: photo.id, fileId: meta.id };
      } catch(e) { return { success: false, error: e.message }; }
    },

    getPhotos: async function (p) {
      var d    = await loadDb();
      var list = d.photos;
      if (p && p.box)    list = list.filter(function (x) { return x.box    === p.box; });
      if (p && p.itemId) list = list.filter(function (x) { return x.itemId === p.itemId; });
      var enriched = await Promise.all(list.map(async function (x) {
        var url = x.fileId ? await getDownloadUrl(x.fileId) : null;
        return Object.assign({ fileName: x.itemName || '', uploadedAt: x.dateAdded || '' }, x, { url: url, thumbUrl: url, viewUrl: url });
      }));
      return { photos: enriched };
    },

    getItemPhotos: async function (p) { return db.getPhotos(p); },

    deletePhoto: async function (p) {
      var d = await loadDb();
      var ph = d.photos.find(function (x) { return x.id === p.id || x.fileId === p.fileId; });
      if (ph && ph.fileId) {
        fetch(GRAPH + itemBase() + '/items/' + ph.fileId, { method: 'DELETE', headers: hdr() }).catch(function(){});
      }
      d.photos = d.photos.filter(function (x) { return x !== ph; });
      await saveDb();
      return { success: true };
    },

    /* ── Garage Zone ────────────────────────────────────────────── */

    getGarageZone:  async function () { var d = await loadDb(); return { items: d.garageZone }; },
    getGarageItems: async function () { return db.getGarageZone(); },

    addGarageZoneItem: async function (p) {
      var d = await loadDb();
      var item = { id: _uid(), name: p.name||'', desc: p.desc||p.description||'', category: p.category||'', location: p.location||'', qty: p.qty||'1', dateAdded: new Date().toISOString() };
      d.garageZone.push(item);
      await saveDb();
      return { success: true, id: item.id };
    },
    addGarageItem:      async function (p) { return db.addGarageZoneItem(p); },

    editGarageZoneItem: async function (p) {
      var d = await loadDb();
      var item = d.garageZone.find(function (i) { return i.id === p.id; });
      if (!item) return { success: false, error: 'Item not found' };
      ['name','desc','category','location','qty'].forEach(function (k) { if (p[k] !== undefined) item[k] = p[k]; });
      if (p.description !== undefined) item.desc = p.description;
      await saveDb();
      return { success: true };
    },
    editGarageItem:     async function (p) { return db.editGarageZoneItem(p); },

    deleteGarageZoneItem: async function (p) {
      var d = await loadDb();
      d.garageZone = d.garageZone.filter(function (i) { return i.id !== p.id; });
      await saveDb();
      return { success: true };
    },
    removeGarageItem: async function (p) { return db.deleteGarageZoneItem(p); },

    /* ── Search ──────────────────────────────────────────────────── */

    searchAllBoxes: async function (p) {
      var d = await loadDb();
      var q = ((p && p.q) || (p && p.query) || '').toLowerCase();
      if (!q) return { results: [] };
      return {
        results: d.items
          .filter(function (i) { return (i.name+' '+i.desc+' '+i.category+' '+i.box).toLowerCase().includes(q); })
          .map(function (i) { return { itemName: i.name, boxName: i.box, desc: i.desc, category: i.category, qty: i.qty }; })
      };
    },

    /* ── Config ──────────────────────────────────────────────────── */

    getConfig: async function (p) {
      var d = await loadDb();
      if (p && p.key) return { value: d.config[p.key] || null };
      return { config: d.config };
    },

    setConfig: async function (p) {
      var d = await loadDb();
      if (p && p.key) d.config[p.key] = p.value;
      await saveDb();
      return { success: true };
    },

    /* ── Activity ────────────────────────────────────────────────── */
    getRecentActivity: async function () { return { activity: [] }; },
    getActivity:       async function () { return { activity: [] }; },

    /* ── Multi-user stubs (OneDrive is always single-user/admin) ─── */
    getPendingRequests:  async function () { return { requests: [] }; },
    approveRequest:      async function () { return { success: true }; },
    revokeAccess:        async function () { return { success: true }; },
    getUsers:            async function () { return { users: [] }; },
    getApprovedUsers:    async function () { return { users: [] }; },
    requestAccess:       async function () { return { success: true }; },
    submitAccessRequest: async function () { return { success: true }; },
    getMyBoxPerms:       async function () {
      if (!_hh || _hh.role !== 'editor') return { perms: [] };
      var d = await loadDb();
      return { perms: d.boxes.map(function (b) { return { box: b.name }; }) };
    },
    getUserBoxPerms:     async function () { return { perms: [] }; },
    approveUser:         async function () { return { success: true }; },
    denyUser:            async function () { return { success: true }; },
    assignBoxCoOwner:    async function () { return { success: true }; },
    removeBoxCoOwner:    async function () { return { success: true }; },
    removeUser:          async function () { return { success: true }; },
    sendLendReminder:    async function () { return { success: true }; },

    /* ── Smart Add (same Gemini proxy as GDriveDB) ───────────────── */
    analyzePhoto: async function (params) {
      try {
        var mime = params.mimeType || 'image/jpeg';
        var GEMINI_PROXY = 'https://garage.selectitpro.com/api/gemini';
        var r = await fetch(GEMINI_PROXY, {
          method:'POST', headers:{'Content-Type':'application/json'},
          body: JSON.stringify({ image: params.image, mimeType: mime })
        });
        if(!r.ok) throw new Error('Gemini proxy error ' + r.status);
        var parsed = await r.json();
        if(parsed.error) throw new Error(parsed.error);
        return { success:true, name:parsed.name||'', desc:parsed.desc||'', category:parsed.category||'' };
      } catch(e) {
        return { success:false, error:'Could not analyze photo: '+(e.message||e) };
      }
    }

  }; // end db object

  return db;
})();
