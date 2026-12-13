/* أداة الجرد — الواجهة
 * الشاشات: أول تشغيل (رابط السيستم + كود الجهاز) ← الدخول بحساب السيستم ← اختيار المخزن ← الجردة ← إضافة صنف بالكاميرا
 *          ← «رفع» للسيستم (يدوي) ← المدير يراجع ويعتمد. والملف المضغوط (Excel + صور) فاضل كحل احتياطي.
 */
(function () {
  'use strict';
  var C = window.WTCore, X = window.WTXlsx, D = window.WTDB, CAM = window.WTCamera, SY = window.WTSync;
  var APP_VERSION = '2.1.0';
  var CONFIG_URL = C.str((window.WT_CONFIG || {}).apiUrl);
  var $app = document.getElementById('app');
  var S = { user: null, auth: null, apiUrl: '', lists: emptyLists(), deviceCode: '', stack: [], leave: null,
    installEvt: null, sticky: {}, pkg: null, video: null, swWaiting: null, push: null, pushResult: null };
  function emptyLists() { return { stores: [], categories: [], suppliers: [], units: [], kinds: [], groups: [], priceLists: [], drafts: [], names: {}, myStore: '', review: true, gap: 250, batch: 8, at: 0 }; }

  /* ===================== أدوات الواجهة ===================== */

  var ICON = {
    back: '<path d="M9 5l7 7-7 7"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    camera: '<path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="3.5"/>',
    image: '<rect x="4" y="5" width="16" height="14" rx="2"/><circle cx="9" cy="10" r="1.6"/><path d="M5 18l5-5 3 3 2-2 4 4"/>',
    share: '<path d="M12 4v11M8 8l4-4 4 4"/><path d="M5 13v6h14v-6"/>',
    download: '<path d="M12 4v11M8 11l4 4 4-4"/><path d="M5 19h14"/>',
    gear: '<circle cx="12" cy="12" r="3"/><path d="M12 3v3M12 18v3M3 12h3M18 12h3M5.6 5.6l2.1 2.1M16.3 16.3l2.1 2.1M5.6 18.4l2.1-2.1M16.3 7.7l2.1-2.1"/>',
    help: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.7.3-1 .9-1 1.6V14"/><path d="M12 17.2v.1"/>',
    out: '<path d="M14 4h5v16h-5"/><path d="M10 8l-4 4 4 4M6 12h9"/>',
    box: '<path d="M4 8l8-4 8 4v8l-8 4-8-4z"/><path d="M4 8l8 4 8-4M12 12v8"/>',
    check: '<path d="M5 12l4 4 10-10"/>',
    trash: '<path d="M5 7h14M10 7V5h4v2M7 7l1 12h8l1-12"/>'
  };
  function icon(n) {
    var s = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    s.setAttribute('viewBox', '0 0 24 24'); s.setAttribute('fill', 'none'); s.setAttribute('stroke', 'currentColor');
    s.setAttribute('stroke-width', '1.8'); s.setAttribute('stroke-linecap', 'round'); s.setAttribute('stroke-linejoin', 'round'); s.setAttribute('aria-hidden', 'true');
    s.innerHTML = ICON[n] || '';
    return s;
  }
  function h(tag, a, kids) {
    var el = document.createElement(tag);
    a = a || {};
    Object.keys(a).forEach(function (k) {
      var v = a[k];
      if (v === undefined || v === null || v === false) return;
      if (k === 'cls') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k.slice(0, 2) === 'on' && typeof v === 'function') el.addEventListener(k.slice(2), v);
      else if (k === 'value') el.value = v;
      else if (k === 'checked' || k === 'disabled' || k === 'selected' || k === 'open') el[k] = !!v;
      else el.setAttribute(k, v === true ? '' : v);
    });
    (Array.isArray(kids) ? kids : kids === undefined || kids === null ? [] : [kids]).forEach(function (c) {
      if (c === null || c === undefined || c === false) return;
      el.appendChild(typeof c === 'string' || typeof c === 'number' ? document.createTextNode(String(c)) : c);
    });
    return el;
  }
  function btn(text, onclick, cls, ic) { return h('button', { cls: 'btn ' + (cls || ''), type: 'button', onclick: onclick }, [ic ? icon(ic) : null, h('span', { text: text })]); }
  function clear(el) { while (el.firstChild) el.removeChild(el.firstChild); }
  function field(label, input, o) {
    o = o || {};
    return h('label', { cls: 'field' + (o.err ? ' err' : '') }, [h('span', {}, [label, o.req ? h('span', { cls: 'req', text: ' *' }) : null]), input, o.hint ? h('small', { text: o.hint }) : null]);
  }
  function input(value, o) {
    o = o || {};
    var el = h('input', { type: o.type || 'text', value: value === undefined || value === null ? '' : String(value), placeholder: o.ph, inputmode: o.mode, autocomplete: o.ac || 'off', maxlength: o.max, dir: o.dir, enterkeyhint: o.enter });
    if (o.onInput) el.addEventListener('input', function () { o.onInput(el.value); });
    return el;
  }
  function select(options, value, onChange, empty) {
    var el = h('select', {}, [empty !== undefined ? h('option', { value: '', text: empty }) : null].concat(options.map(function (o) { return h('option', { value: o, text: o }); })));
    el.value = value || '';
    if (value && el.value !== value) { el.appendChild(h('option', { value: value, text: value + ' (مش في القايمة)' })); el.value = value; }
    if (onChange) el.addEventListener('change', function () { onChange(el.value); });
    return el;
  }
  function alertBox(kind, msg, list) { return h('div', { cls: 'alert ' + kind, role: kind === 'err' ? 'alert' : null }, [msg ? h('div', { text: msg }) : null, list && list.length ? h('ul', {}, list.map(function (x) { return h('li', { text: x }); })) : null]); }
  var toastT = null;
  function toast(msg) {
    var t = document.getElementById('toast'); t.textContent = msg; t.classList.add('on');
    clearTimeout(toastT); toastT = setTimeout(function () { t.classList.remove('on'); }, 2600);
  }
  function fmtNum(n) { var x = C.num(n); return x === null || isNaN(x) ? '' : String(Math.round(x * 100) / 100); }
  function fmtDate(t) { if (!t) return ''; var d = new Date(t); return C.pad(d.getDate(), 2) + '/' + C.pad(d.getMonth() + 1, 2) + '/' + d.getFullYear() + ' ' + C.pad(d.getHours(), 2) + ':' + C.pad(d.getMinutes(), 2); }
  function fmtSize(b) { return b >= 1048576 ? (b / 1048576).toFixed(1) + ' ميجا' : Math.max(1, Math.round(b / 1024)) + ' كيلو'; }
  function errMsg(e) { return (e && e.message) || String(e || 'حصل خطأ'); }

  /** نافذة من تحت. buttons: [{text, cls, value}] → Promise(value) */
  function sheet(title, body, buttons) {
    return new Promise(function (resolve) {
      var ov = h('div', { cls: 'overlay', role: 'dialog', 'aria-modal': 'true' });
      var close = function (v) { ov.remove(); document.removeEventListener('keydown', onKey); resolve(v); };
      var onKey = function (e) { if (e.key === 'Escape') close(null); };
      var box = h('div', { cls: 'sheet' }, [title ? h('h2', { text: title }) : null].concat(Array.isArray(body) ? body : [body]).concat([
        h('div', { cls: 'btns' }, (buttons || [{ text: 'تمام', value: true }]).map(function (b) {
          return h('button', { cls: 'btn block ' + (b.cls || ''), type: 'button', onclick: function () { if (b.check && !b.check()) return; close(b.value); } }, b.text);
        }))]));
      ov.appendChild(box);
      ov.addEventListener('click', function (e) { if (e.target === ov) close(null); });
      document.addEventListener('keydown', onKey);
      document.body.appendChild(ov);
      var f = box.querySelector('input,select,textarea'); if (f) setTimeout(function () { f.focus(); }, 50);
    });
  }
  function confirmBox(title, msg, yes, danger) {
    return sheet(title, msg ? h('p', { cls: 'muted', text: msg }) : null, [{ text: yes || 'تأكيد', cls: danger ? 'danger' : '', value: true }, { text: 'رجوع', cls: 'ghost', value: false }]);
  }

  /* ===================== التنقل ===================== */

  var SCREENS = {};
  function render() {
    var e = S.stack[S.stack.length - 1];
    if (!e) return;
    window.scrollTo(0, 0);
    clear($app);
    if (S.swWaiting) $app.appendChild(updateBar());
    Promise.resolve().then(function () { return SCREENS[e.name](e.params || {}); }).catch(function (err) {
      clear($app); $app.appendChild(h('div', { cls: 'page' }, [alertBox('err', errMsg(err)), h('div', { style: 'margin-top:12px' }, btn('رجوع', function () { home(); }, 'ghost'))]));
    });
  }
  function leaveTo(next) { if (S.leave) { var f = S.leave; S.leave = null; try { f(next); } catch (e) {} } }
  function go(name, params, replace) {
    leaveTo(name);
    var entry = { name: name, params: params || {} };
    if (replace && S.stack.length) S.stack[S.stack.length - 1] = entry;
    else { S.stack.push(entry); history.pushState({ n: S.stack.length }, ''); }
    render();
  }
  function root(name, params) {
    leaveTo(name);
    S.stack = [{ name: name, params: params || {} }];
    history.replaceState({ n: 1 }, '');
    render();
  }
  function back() { if (S.stack.length > 1) history.back(); else home(); }
  window.addEventListener('popstate', function () {
    if (S.stack.length > 1) { var cur = S.stack[S.stack.length - 1]; S.stack.pop(); leaveTo(S.stack[S.stack.length - 1].name); render(); void cur; }
    else history.pushState({ n: 1 }, '');
  });
  function home() { root(S.user ? 'home' : 'login'); }
  function bar(title, sub, o) {
    o = o || {};
    return h('header', { cls: 'bar' }, [
      o.back !== false ? h('button', { type: 'button', 'aria-label': 'رجوع', onclick: o.onBack || back }, icon('back')) : null,
      h('h1', {}, [title, sub ? h('span', { cls: 'sub', text: sub }) : null])
    ].concat(o.right || []));
  }
  function page(kids) { return h('main', { cls: 'page stack' }, kids); }

  function updateBar() {
    return h('div', { cls: 'update' }, [h('span', { cls: 'grow', text: 'فيه نسخة أحدث من الأداة.' }), h('button', { type: 'button', text: 'تحديث', onclick: function () {
      if (S.swWaiting) S.swWaiting.postMessage('skipWaiting');
    } })]);
  }

  /* ===================== الاتصال بالسيستم ===================== */

  function isApprover() { return !!(S.auth && S.auth.profile && S.auth.profile.can_approve); }
  function canSubmit() { return !!(S.auth && S.auth.profile && S.auth.profile.can_submit); }
  /** طلب للسيستم بالتوكن. لو الدخول انتهى أو اتلغى: نرجع لشاشة الدخول والبيانات على الجهاز زي ما هي. */
  function api(action, payload) {
    return SY.call(S.apiUrl, action, S.auth && S.auth.token, payload).then(function (r) {
      if (r.auth && action !== 'intakeLogin') authLost(r.error);
      return r;
    });
  }
  function authLost(msg) {
    D.kvDel('auth'); S.auth = null; S.user = null;
    toast(msg || 'سجّل الدخول تاني');
    root('login');
  }
  function tokenValid(a) { return !!(a && a.token && a.expires_at && new Date(a.expires_at).getTime() > Date.now()); }
  function refreshLists() {
    return api('intakeLists', {}).then(function (r) {
      if (!r.ok) return r;
      var d = r.data;
      return D.put('lists', { type: 'server', data: d, at: Date.now() }).then(function () {
        if (d.profile && S.auth) { S.auth.profile = d.profile; S.user.name = d.profile.full_name; D.kvSet('auth', S.auth); }
        return loadLists();
      }).then(function () { return r; });
    });
  }
  function blobToDataUrl(blob) {
    return new Promise(function (res, rej) {
      try { var fr = new FileReader(); fr.onload = function () { res(fr.result); }; fr.onerror = function () { rej(fr.error); }; fr.readAsDataURL(blob); }
      catch (e) { // متصفحات قديمة أو بيئة الاختبار
        blob.arrayBuffer().then(function (buf) {
          var u = new Uint8Array(buf), s = '', i;
          for (i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
          res('data:' + (blob.type || 'application/octet-stream') + ';base64,' + btoa(s));
        }, rej);
      }
    });
  }

  /* ===================== البيانات ===================== */

  /** القوائم من السيستم (متخزنة على الجهاز للشغل من غير نت). */
  function loadLists() {
    return D.get('lists', 'server').then(function (rec) {
      var L = emptyLists(), d = rec && rec.data;
      if (d) {
        L.stores = d.stores || []; L.categories = d.categories || []; L.suppliers = d.suppliers || []; L.units = d.units || [];
        L.groups = d.unit_groups || []; L.priceLists = d.price_lists || []; L.drafts = d.purchase_drafts || [];
        L.kinds = (d.uom_kinds && d.uom_kinds.length) ? d.uom_kinds : L.groups.map(function (g) { return g.base; });
        (d.item_names || []).forEach(function (n) { L.names[n] = 1; });
        L.myStore = d.my_store || ''; L.review = d.review !== false; L.gap = Number(d.gap_ms) >= 0 ? Number(d.gap_ms) : 250;
        L.batch = Number(d.batch_items) || 8; L.at = rec.at || 0;
      }
      S.lists = L;
    });
  }
  /** أصناف المستخدم ده على الجهاز (مع الجردة بتاعة كل صنف). */
  function myItems() {
    return Promise.all([D.all('counts'), D.all('items')]).then(function (r) {
      var counts = {}; r[0].forEach(function (c) { if (S.user && c.userId === S.user.id) counts[c.id] = c; });
      return r[1].filter(function (it) { return counts[it.countId]; }).map(function (it) { return { it: it, count: counts[it.countId] }; })
        .sort(function (a, b) { return (a.it.createdAt || 0) - (b.it.createdAt || 0); });
    });
  }
  function syncStatus(it) {
    if (it.exportedAt) return 'file';
    var s = it.sync && it.sync.status;
    return s === 'PENDING' || s === 'APPROVED' || s === 'REJECTED' || s === 'error' ? s : 'new';
  }
  function syncBadge(it) {
    var st = syncStatus(it);
    if (st === 'APPROVED') return h('span', { cls: 'badge ok', text: 'اتضاف' });
    if (st === 'PENDING') return h('span', { cls: 'badge acc', text: 'مستني المراجعة' });
    if (st === 'REJECTED') return h('span', { cls: 'badge err', text: 'مرفوض' });
    if (st === 'error') return h('span', { cls: 'badge err', text: 'فيه خطأ' });
    if (st === 'file') return h('span', { cls: 'badge', text: 'في الملف' });
    return h('span', { cls: 'badge', text: 'مش مرفوع' });
  }
  function countItems(countId) { return D.byIndex('items', 'countId', countId).then(function (l) { return l.sort(function (a, b) { return (a.createdAt || 0) - (b.createdAt || 0); }); }); }

  function makeThumb(blob) {
    var load = window.createImageBitmap ? createImageBitmap(blob) : new Promise(function (res, rej) { var i = new Image(); i.onload = function () { res(i); }; i.onerror = rej; i.src = URL.createObjectURL(blob); });
    return load.then(function (img) {
      var w = img.width || img.naturalWidth, hh = img.height || img.naturalHeight, s = 160 / Math.max(w, hh);
      var c = document.createElement('canvas'); c.width = Math.round(w * s); c.height = Math.round(hh * s);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      return new Promise(function (res) { c.toBlob(function (b) { res(b); }, 'image/jpeg', 0.7); });
    }).catch(function () { return null; });
  }

  /* ===================== أول تشغيل ===================== */

  SCREENS.setup = function () {
    var url = input(S.apiUrl || CONFIG_URL, { dir: 'ltr', ph: 'https://script.google.com/macros/s/…/exec', mode: 'url' });
    var dc = input(S.deviceCode, { mode: 'numeric', max: 2, ph: '01', dir: 'ltr' }), msg = h('div');
    var go1 = btn('حفظ', function () {
      clear(msg);
      var e = [], code = C.digits(dc.value), u = C.str(url.value);
      if (!SY.isUrl(u)) e.push('رابط السيستم لازم يكون رابط النشر من Apps Script وآخره /exec');
      if (!C.validDeviceCode(code)) e.push('كود الجهاز رقمين بالظبط (مثال: 01)');
      if (e.length) return msg.appendChild(alertBox('err', '', e));
      go1.disabled = true;
      Promise.all([D.kvSet('deviceCode', code), u === CONFIG_URL ? D.kvDel('apiUrl') : D.kvSet('apiUrl', u), D.kvSet('setupAt', Date.now())])
        .then(function () { S.deviceCode = code; S.apiUrl = u; D.persist(); toast('تم حفظ الإعداد'); root('login'); })
        .catch(function (err) { go1.disabled = false; msg.appendChild(alertBox('err', errMsg(err))); });
    }, 'block');
    $app.appendChild(bar('أداة الجرد', S.deviceCode ? 'رابط السيستم وكود الجهاز' : 'أول تشغيل على الجهاز ده', { back: !!S.deviceCode }));
    $app.appendChild(page([
      h('div', { cls: 'card' }, [h('h2', { text: 'إعداد الجهاز' }),
        h('p', { cls: 'muted', text: 'الخطوة دي بتتعمل مرة واحدة على كل موبايل. بعدها كل موظف يدخل باسم المستخدم وكلمة السر بتوعه في السيستم.' }),
        field('رابط السيستم', url, { req: true, hint: CONFIG_URL ? 'متكتب من إعداد الأداة. سيبه زي ما هو إلا لو المدير قالك رابط تاني.' : 'رابط النشر بتاع السيستم (آخره /exec). خده من المدير.' }),
        field('كود الجهاز', dc, { req: true, hint: 'رقمين، مختلفين لكل موبايل (01، 02، 03…). بيستخدم في باركود الملف الاحتياطي بس. لو الموبايل ده اتمسحت بيانات الأداة عليه قبل كده، اختار كود ماتستخدمش قبل كده.' }),
        msg, h('div', { style: 'margin-top:14px' }, go1)])
    ]));
  };

  /* ===================== الدخول ===================== */

  SCREENS.login = function () {
    return D.kvGet('lastUser', '').then(function (last) {
      var un = input(last, { ac: 'username', dir: 'ltr', enter: 'next' });
      var pw = input('', { type: 'password', ac: 'current-password', enter: 'go' }), msg = h('div');
      var doLogin = function () {
        clear(msg);
        var u = C.str(un.value);
        if (!u) return msg.appendChild(alertBox('err', 'اكتب اسم المستخدم'));
        if (!pw.value) return msg.appendChild(alertBox('err', 'اكتب كلمة السر'));
        loginBtn.disabled = true;
        SY.call(S.apiUrl, 'intakeLogin', '', { username: u, password: pw.value, device: 'جهاز ' + S.deviceCode }).then(function (r) {
          if (!r.ok) {
            loginBtn.disabled = false; pw.value = '';
            return msg.appendChild(alertBox('err', r.net ? 'الدخول محتاج نت. اتصل بالنت وجرّب تاني. (بعد الدخول تقدر تشتغل من غير نت)' : r.error));
          }
          S.auth = { token: r.data.token, expires_at: r.data.expires_at, profile: r.data.profile, username: u, at: Date.now() };
          S.user = { id: r.data.profile.user_id, name: r.data.profile.full_name };
          return Promise.all([D.kvSet('auth', S.auth), D.kvSet('lastUser', u)]).then(function () { return refreshLists(); }).then(function (lr) {
            D.persist();
            if (lr && !lr.ok) toast('دخلت، بس القوائم ماتحملتش: ' + (lr.error || ''));
            root('home');
          });
        }).catch(function (e) { loginBtn.disabled = false; msg.appendChild(alertBox('err', errMsg(e))); });
      };
      pw.addEventListener('keydown', function (e) { if (e.key === 'Enter') doLogin(); });
      var loginBtn = btn('دخول', doLogin, 'block');
      $app.appendChild(bar('أداة الجرد', 'تسجيل الدخول', { back: false, right: [h('button', { type: 'button', 'aria-label': 'المساعدة', onclick: function () { go('help'); } }, icon('help'))] }));
      $app.appendChild(page([
        h('div', { cls: 'card' }, [h('p', { cls: 'muted small', style: 'margin-top:0', text: 'ادخل باسم المستخدم وكلمة السر بتوعك في السيستم.' }),
          field('اسم المستخدم', un), field('كلمة السر', pw), msg, h('div', { style: 'margin-top:14px' }, loginBtn)]),
        installCard(),
        h('div', { cls: 'center' }, [h('button', { cls: 'linkbtn', type: 'button', text: 'رابط السيستم وكود الجهاز', onclick: function () { go('setup'); } })]),
        h('p', { cls: 'center muted small', text: 'النسخة ' + APP_VERSION + ' · كود الجهاز ' + (S.deviceCode || '—') })
      ]));
    });
  };
  function installCard() {
    if (!S.installEvt) return null;
    return h('div', { cls: 'card row' }, [h('div', { cls: 'grow' }, [h('h3', { text: 'تثبيت الأداة على الموبايل' }), h('div', { cls: 'muted small', text: 'علشان تفتحها من الشاشة الرئيسية وتشتغل من غير نت.' })]),
      btn('تثبيت', function () { var ev = S.installEvt; S.installEvt = null; ev.prompt(); ev.userChoice.then(function () { render(); }); }, 'small ghost')]);
  }
  /* ===================== الرئيسية ===================== */

  SCREENS.home = function () {
    return Promise.all([D.all('counts'), loadLists(), myItems()]).then(function (r) {
      var mine = r[0].filter(function (c) { return c.userId === S.user.id; }).sort(function (a, b) { return (b.startedAt || 0) - (a.startedAt || 0); });
      var open = mine.filter(function (c) { return c.status !== 'done'; }), done = mine.filter(function (c) { return c.status === 'done'; }).slice(0, 30);
      var st = { new: 0, error: 0, PENDING: 0, APPROVED: 0, REJECTED: 0 };
      r[2].forEach(function (x) { var k = syncStatus(x.it); if (st[k] !== undefined) st[k]++; });
      var toPush = st.new + st.error;
      var def = S.lists.stores.length === 1 ? S.lists.stores[0] : (S.lists.stores.indexOf(S.lists.myStore) !== -1 ? S.lists.myStore : '');
      var store = select(S.lists.stores, def, null, '— اختار المخزن —');
      var msg = h('div');
      var start = btn('بدء الجرد', function () {
        clear(msg);
        if (!store.value) return msg.appendChild(alertBox('err', 'اختار المخزن اللي هتجرده'));
        var c = { id: C.uuid(), storeName: store.value, userId: S.user.id, userName: S.user.name, startedAt: Date.now(), status: 'open', deviceCode: S.deviceCode };
        D.put('counts', c).then(function () { go('count', { id: c.id }); });
      }, 'block', 'plus');
      $app.appendChild(bar(S.user.name, 'أداة الجرد', { back: false, right: [
        h('button', { type: 'button', 'aria-label': 'المساعدة', onclick: function () { go('help'); } }, icon('help')),
        h('button', { type: 'button', 'aria-label': 'خروج', onclick: logout }, [icon('out'), h('span', { cls: 'small', text: 'خروج' })])] }));
      var syncCard = (toPush || st.PENDING || st.APPROVED || st.REJECTED || S.push) ? h('div', { cls: 'card' }, [
        h('h2', { text: 'الرفع للسيستم' }),
        h('div', { cls: 'stats' }, [stat(toPush, 'مش مرفوع'), stat(st.PENDING, 'مستني المراجعة'), stat(st.APPROVED, 'اتضاف')]),
        st.REJECTED ? alertBox('err', st.REJECTED + ' صنف اترفضوا. افتح «الأصناف المرفوعة» وشوف السبب.') : null,
        st.error ? alertBox('warn', st.error + ' صنف فيهم خطأ من السيستم. افتح «الأصناف المرفوعة» وصلّحهم.') : null,
        h('div', { cls: 'row wrap', style: 'margin-top:12px;gap:8px' }, [
          toPush && canSubmit() ? btn(S.push ? 'جاري الرفع…' : 'رفع (' + toPush + ')', function () { go('queue', { start: true }); }, '', 'share') : null,
          btn('الأصناف المرفوعة', function () { go('queue'); }, 'ghost')])]) : null;
      $app.appendChild(page([
        !S.lists.at ? alertBox('warn', 'القوائم (المخازن والتصنيفات والموردين) لسه ماتحملتش من السيستم. اتصل بالنت ودوس «تحديث القوائم» تحت.') : null,
        !canSubmit() && !isApprover() ? alertBox('warn', 'حسابك مالوش صلاحية رفع الأصناف. اطلبها من المدير.') : null,
        syncCard,
        isApprover() ? h('button', { cls: 'li card', type: 'button', onclick: function () { go('review'); } }, [h('div', { cls: 'thumb empty' }, icon('check')),
          h('div', { cls: 'grow' }, [h('div', { cls: 't', text: 'مراجعة الأصناف المرفوعة' }), h('div', { cls: 's', text: 'اعتماد أو رفض الأصناف اللي الموظفين رفعوها' })])]) : null,
        h('div', { cls: 'card' }, [h('h2', { text: 'جردة جديدة' }),
          S.lists.stores.length ? field('المخزن', store, { hint: 'كل الأصناف اللي هتسجلها هتتسجل على المخزن ده.' }) : alertBox('warn', 'مفيش مخازن. حدّث القوائم من السيستم.'),
          msg, S.lists.stores.length ? h('div', { style: 'margin-top:12px' }, start) : null]),
        open.length ? h('h3', { text: 'جردات مفتوحة' }) : null,
        open.length ? countList(open) : null,
        done.length ? h('h3', { text: 'جردات اتعملها ملف' }) : null,
        done.length ? countList(done) : null,
        installCard(),
        h('div', { cls: 'center stack', style: 'gap:6px' }, [
          h('div', { cls: 'muted small', text: S.lists.at ? 'القوائم من السيستم: آخر تحديث ' + fmtDate(S.lists.at) : 'القوائم ماتحملتش لسه' }),
          h('button', { cls: 'linkbtn', type: 'button', text: 'تحديث القوائم من السيستم', onclick: function (e) {
            var b = e.currentTarget; b.disabled = true; b.textContent = 'جاري التحديث…';
            refreshLists().then(function (lr) { if (!lr) return; if (lr.ok) { toast('اتحدّثت القوائم'); render(); } else { b.disabled = false; b.textContent = 'تحديث القوائم من السيستم'; toast(lr.net ? 'مفيش نت' : lr.error); } });
          } }),
          isApprover() ? h('button', { cls: 'linkbtn', type: 'button', text: 'إعدادات الجهاز', onclick: function () { go('admin'); } }) : null])
      ]));
    });
  };
  function countList(list) {
    var box = h('div', { cls: 'list' });
    list.forEach(function (c) {
      var info = h('div', { cls: 's' }, fmtDate(c.startedAt));
      box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { go('count', { id: c.id }); } }, [
        h('div', { cls: 'thumb empty' }, icon('box')),
        h('div', { cls: 'grow' }, [h('div', { cls: 't', text: c.storeName }), info]),
        c.status === 'done' ? h('span', { cls: 'badge ok', text: 'اتصدّرت' }) : h('span', { cls: 'badge acc', text: 'مفتوحة' })]));
      countItems(c.id).then(function (items) {
        var up = items.filter(function (it) { var k = syncStatus(it); return k === 'PENDING' || k === 'APPROVED'; }).length;
        info.textContent = fmtDate(c.startedAt) + ' · ' + items.length + ' صنف' + (up ? ' · ' + up + ' مرفوع' : '');
      });
    });
    return box;
  }
  function logout() {
    myItems().then(function (l) {
      var left = l.filter(function (x) { return SY.needsPush(x.it); }).length;
      return confirmBox('خروج؟', left ? 'فيه ' + left + ' صنف لسه ماترفعوش. هيفضلوا على الموبايل ده ويظهروا لما تدخل تاني.' : 'هتحتاج نت علشان تدخل تاني.', 'خروج');
    }).then(function (ok) {
      if (!ok) return;
      var tok = S.auth && S.auth.token;
      if (tok) SY.call(S.apiUrl, 'intakeLogout', tok, {}).catch(function () {});
      D.kvDel('auth'); S.auth = null; S.user = null; root('login');
    });
  }

  /* ===================== الجردة ===================== */

  SCREENS.count = function (p) {
    return Promise.all([D.get('counts', p.id), countItems(p.id), D.kvGet('draft:' + p.id)]).then(function (r) {
      var count = r[0], items = r[1], draft = r[2];
      if (!count) throw new Error('الجردة دي مش موجودة');
      var done = count.status === 'done';
      var photos = 0, qty = 0, unsent = items.filter(function (it) { return SY.needsPush(it); }).length;
      items.forEach(function (it) {
        photos += (it.photoIds || []).length;
        if (C.hasVariants(it)) it.variants.forEach(function (v) { qty += C.num(v.qty) > 0 ? C.num(v.qty) : 0; });
        else qty += C.num(it.qty) > 0 ? C.num(it.qty) : 0;
      });
      var search = items.length > 8 ? input('', { ph: 'بحث باسم الصنف' }) : null;
      var listBox = h('div');
      var urls = [];
      var drawList = function () {
        clear(listBox);
        var q = search ? C.nameKey(search.value) : '';
        var shown = items.filter(function (it) { return !q || C.nameKey(it.name).indexOf(q) !== -1; }).reverse();
        if (!items.length) return listBox.appendChild(h('div', { cls: 'card empty-state' }, [h('div', { text: 'مفيش أصناف لسه.' }), done ? null : h('div', { cls: 'small', text: 'اضغط «إضافة صنف» وابدأ صوّر وسجّل.' })]));
        var box = h('div', { cls: 'list' });
        shown.forEach(function (it) {
          var errs = C.validateItem(it, { categories: S.lists.categories, suppliers: S.lists.suppliers });
          var th;
          if (it.thumb) { var u = URL.createObjectURL(it.thumb); urls.push(u); th = h('img', { cls: 'thumb', src: u, alt: '' }); }
          else th = h('div', { cls: 'thumb empty' }, icon('image'));
          var q2 = C.hasVariants(it) ? it.variants.length + ' لون/مقاس' : 'الكمية ' + (fmtNum(it.qty) || '0');
          var locked = done || syncStatus(it) === 'APPROVED';
          var sub = q2 + ' · البيع ' + (fmtNum(it.retail) || '—') + ' · ' + (it.photoIds || []).length + ' صورة';
          var why = it.sync && (it.sync.status === 'error' || it.sync.status === 'REJECTED') && it.sync.error ? it.sync.error : '';
          box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { if (locked) return viewItem(it); openItem(count.id, it.id); } }, [th,
            h('div', { cls: 'grow' }, [h('div', { cls: 't', text: it.name }), h('div', { cls: 's', text: sub }), why ? h('div', { cls: 's', style: 'color:var(--danger)', text: why }) : null]),
            errs.length && !locked ? h('span', { cls: 'badge err', text: 'ناقص' }) : syncBadge(it)]));
        });
        listBox.appendChild(box);
      };
      if (search) search.addEventListener('input', drawList);
      drawList();
      S.leave = function () { urls.forEach(function (u) { URL.revokeObjectURL(u); }); };
      var right = [];
      if (done) right.push(h('button', { type: 'button', 'aria-label': 'مسح الجردة', onclick: function () { delCount(count); } }, icon('trash')));
      $app.appendChild(bar(count.storeName, (done ? 'منتهية · ' : 'جردة مفتوحة · ') + fmtDate(count.startedAt), { right: right }));
      $app.appendChild(page([
        h('div', { cls: 'stats' }, [stat(items.length, 'صنف'), stat(photos, 'صورة'), stat(fmtNum(qty) || '0', 'إجمالي الكمية'), stat(items.length - unsent, 'مرفوع / في ملف')]),
        done ? alertBox('ok', 'الجردة دي اتصدّرت يوم ' + fmtDate(count.finishedAt) + ' في الملف ' + (count.zipName || '') + '.') : null,
        !done && draft ? alertBox('warn', 'فيه صنف كنت بتسجله ولسه ما اتحفظش.') : null,
        !done && draft ? btn('كمّل الصنف اللي ما اتحفظش', function () { go('item', { countId: count.id, itemId: draft.itemId || '' }); }, 'block ghost') : null,
        search, listBox
      ]));
      var act = h('div', { cls: 'actions' });
      if (done) {
        act.appendChild(btn('الملف (مشاركة / تنزيل)', function () { go('done', { id: count.id }); }, '', 'share'));
        act.appendChild(btn('فتح للتعديل', function () { reopen(count); }, 'ghost'));
      } else {
        act.appendChild(btn('إضافة صنف', function () { openItem(count.id, ''); }, '', 'camera'));
        if (unsent && canSubmit()) act.appendChild(btn('رفع (' + unsent + ')', function () { go('queue', { start: true, countId: count.id }); }, 'ghost', 'share'));
        act.appendChild(btn('ملف احتياطي', function () { go('finish', { id: count.id }); }, 'ghost', 'download'));
      }
      $app.appendChild(act);
    });
  };
  function stat(v, l) { return h('div', { cls: 'stat' }, [h('b', { cls: 'num', text: String(v) }), h('span', { text: l })]); }
  /** فتح صنف. لو فيه صنف تاني لسه ما اتحفظش في نفس الجردة، نسأل الأول علشان صوره ماتضيعش. */
  function openItem(countId, itemId) {
    if (S.push) return toast('استنى الرفع يخلص الأول');
    D.kvGet('draft:' + countId).then(function (draft) {
      if (!draft || (draft.itemId || '') === (itemId || '')) return go('item', { countId: countId, itemId: itemId });
      sheet('فيه صنف ما اتحفظش', h('p', { cls: 'muted', text: 'بدأت تسجل صنف' + (draft.f && draft.f.name ? ' «' + draft.f.name + '»' : '') + ' ولسه ما اتحفظش. تكمّله الأول ولا تمسحه؟' }), [
        { text: 'كمّل الصنف اللي ما اتحفظش', value: 'cont' }, { text: 'امسحه وكمّل', value: 'drop', cls: 'danger' }, { text: 'رجوع', value: null, cls: 'ghost' }]).then(function (a) {
        if (a === 'cont') go('item', { countId: countId, itemId: draft.itemId || '' });
        if (a === 'drop') discardDraft(countId).then(function () { go('item', { countId: countId, itemId: itemId }); });
      });
    });
  }
  function discardDraft(countId) {
    return D.kvDel('draft:' + countId).then(function () { return D.all('kv'); }).then(function (all) {
      return D.cleanupDrafts(all.filter(function (x) { return /^draft:/.test(x.k) && x.v && x.v.draftKey; }).map(function (x) { return x.v.draftKey; }));
    });
  }
  function reopen(count) {
    confirmBox('فتح الجردة للتعديل؟', 'الأصناف اللي في الملف هتفضل محسوبة على الملف ومش هتترفع مباشرة. لو كنت رفعت الملف على السيستم، الأصناف اللي اترفعت هتتخطى لو رفعتها تاني (نفس الاسم)، لكن الصور هتتضاف تاني.', 'فتح للتعديل').then(function (ok) {
      if (!ok) return;
      count.status = 'open'; count.reopenedAt = Date.now();
      D.put('counts', count).then(function () { S.pkg = null; go('count', { id: count.id }, true); });
    });
  }
  function delCount(count) {
    confirmBox('مسح الجردة من الموبايل؟', 'هتتمسح الأصناف والصور بتاعتها من الأداة. اعمل كده بعد ما تتأكد إن الملف اترفع على السيستم. أرقام الباركود مش هتتكرر بعد المسح.', 'مسح نهائي', true).then(function (ok) {
      if (!ok) return;
      D.deleteCount(count.id).then(function () { S.pkg = null; toast('اتمسحت الجردة'); back(); });
    });
  }
  function viewItem(it) {
    var rows = C.rowsOf(it);
    sheet(it.name, [h('dl', { cls: 'kv' }, [
      h('dt', { text: 'التصنيف' }), h('dd', { text: it.category || '—' }),
      h('dt', { text: 'سعر البيع' }), h('dd', { text: fmtNum(it.retail) || '—' }),
      h('dt', { text: 'سعر التكلفة' }), h('dd', { text: fmtNum(it.cost) || '—' }),
      it.supplier ? h('dt', { text: 'المورد' }) : null, it.supplier ? h('dd', { text: it.supplier }) : null,
      it.invoice ? h('dt', { text: 'فاتورة الشراء' }) : null, it.invoice ? h('dd', { cls: 'ltr', text: it.invoice + ' (مسودة في السيستم)' }) : null,
      h('dt', { text: 'الصور' }), h('dd', { text: String((it.photoIds || []).length) }),
      h('dt', { text: 'الحالة' }), h('dd', {}, syncBadge(it)),
      it.sync && it.sync.sku ? h('dt', { text: 'الكود في السيستم' }) : null, it.sync && it.sync.sku ? h('dd', { cls: 'ltr', text: it.sync.sku }) : null,
      h('dt', { text: 'الباركود' }), h('dd', { cls: 'ltr', text: it.sync && it.sync.barcode ? it.sync.barcode + ' (من السيستم)' : rows.map(function (r) { return r.barcode; }).join('، ') + (it.exportedAt ? '' : ' (للملف الاحتياطي بس)') })
    ])], [{ text: 'رجوع', cls: 'ghost', value: null }]);
  }

  /* ===================== إضافة / تعديل صنف ===================== */

  var FIELDS = ['name', 'retail', 'cost', 'qty', 'supplierCode', 'category', 'supplier', 'wholesale', 'unit', 'units', 'defSale', 'defPurchase', 'qtyUnit', 'minQty', 'description', 'sellWholesale', 'gallery', 'invoice'];

  // لقطة من حالة الصنف عشان نعرف اتغير ولا لأ (حقول، ألوان، ترتيب الصور، المحذوف)
  function snapItem(f, variants, photoIds, removed, extra, prices) {
    return JSON.stringify({
      u: (extra || []).map(function (x) { return [x.kind || '', String(x.factor === undefined ? '' : x.factor)]; }),
      pr: Object.keys(prices || {}).sort().filter(function (k) { return String(prices[k]).trim(); }).map(function (k) { return k + '=' + prices[k]; }),
      f: FIELDS.map(function (k) { var v = f[k]; return v === undefined || v === null ? '' : String(v); }),
      v: (variants || []).map(function (x) { return [x.name || '', x.color || '', String(x.qty === undefined ? '' : x.qty), x.supplierCode || '']; }),
      p: photoIds || [], r: removed || []
    });
  }

  /** الوحدة الأساسية الافتراضية: وحدة المجموعة الافتراضية في السيستم، أو «قطعة». */
  function defaultKind() {
    var g = S.lists.groups.filter(function (x) { return x.is_default; })[0], k = S.lists.kinds;
    if (g && (!k.length || k.indexOf(g.base) !== -1)) return g.base;
    return k.indexOf('قطعة') !== -1 ? 'قطعة' : (k[0] || '');
  }

  SCREENS.item = function (p) {
    var countId = p.countId, itemId = p.itemId || '';
    return Promise.all([D.get('counts', countId), itemId ? D.get('items', itemId) : null, D.kvGet('draft:' + countId), countItems(countId)]).then(function (r) {
      var count = r[0], item = r[1], draft = r[2], others = r[3].filter(function (x) { return x.id !== itemId; });
      if (!count || count.status === 'done') throw new Error('الجردة دي منتهية. افتحها للتعديل الأول');
      if (itemId && !item) throw new Error('الصنف ده مش موجود');
      if (item && syncStatus(item) === 'APPROVED') throw new Error('الصنف ده اتضاف للسيستم خلاص. أي تعديل عليه يبقى من السيستم نفسه.');
      var F = { id: itemId || C.uuid(), isNew: !itemId, f: {}, variants: [], extra: [], prices: {}, manual: {}, photos: [], removed: [], draftKey: C.uuid(), restored: false };
      if (item) {
        FIELDS.forEach(function (k) { F.f[k] = item[k] === undefined ? '' : item[k]; });
        F.variants = (item.variants || []).map(function (v) { return { vid: v.vid, name: v.name, color: v.color, qty: v.qty, supplierCode: v.supplierCode, barcode: v.barcode }; });
        F.extra = (item.extra || []).map(function (u) { return { kind: u.kind, factor: u.factor }; });
        F.prices = Object.assign({}, item.prices || {}); F.manual = Object.assign({}, item.manual || {});
      } else {
        FIELDS.forEach(function (k) { F.f[k] = ''; });
        var st = S.sticky[countId] || {};
        F.f.category = st.category || ''; F.f.supplier = st.supplier || ''; F.f.invoice = st.invoice || '';
        F.f.unit = st.unit || defaultKind();
      }
      var use = draft && (draft.itemId || '') === itemId ? draft : null;
      var photoIds = item ? (item.photoIds || []).slice() : [];
      F.base = snapItem(F.f, F.variants, photoIds, [], F.extra, F.prices);
      if (use) {
        F.f = Object.assign(F.f, use.f || {}); F.variants = use.variants || F.variants; F.draftKey = use.draftKey; F.removed = use.removed || [];
        F.extra = use.extra || F.extra; F.prices = use.prices || F.prices; F.manual = use.manual || F.manual;
        photoIds = use.photoIds || photoIds; F.restored = true;
      } else if (draft && (draft.itemId || '') !== itemId) {
        // مسودة لصنف تاني: نسيبها، هتظهر في شاشة الجردة
      }
      return Promise.all(photoIds.map(function (id) { return D.get('photos', id); })).then(function (ps) {
        ps.forEach(function (ph) { if (ph) F.photos.push({ id: ph.id, url: URL.createObjectURL(ph.blob), size: ph.size, type: ph.type, isNew: ph.owner !== F.id }); });
        drawItem(count, item, F, others);
      });
    });
  };

  function drawItem(count, item, F, others) {
    var errBox = h('div'), saving = false, queue = Promise.resolve(), pending = 0, dTimer = null;
    var saveDraft = function () {
      clearTimeout(dTimer);
      dTimer = setTimeout(function () {
        D.kvSet('draft:' + count.id, { itemId: F.isNew ? '' : F.id, draftKey: F.draftKey, f: F.f, variants: F.variants, extra: F.extra, prices: F.prices, manual: F.manual,
          photoIds: F.photos.map(function (x) { return x.id; }), removed: F.removed, at: Date.now() });
      }, 300);
    };
    var dirty = function () { return F.restored || snapItem(F.f, F.variants, F.photos.map(function (x) { return x.id; }), F.removed, F.extra, F.prices) !== F.base; };
    var set = function (k) { return function (v) { F.f[k] = v; saveDraft(); }; };

    /* ----- الكاميرا والصور ----- */
    if (!S.video) S.video = h('video', { autoplay: true, playsinline: true, muted: true });
    var video = S.video;
    var camMsg = h('div', { cls: 'msg', text: 'جاري فتح الكاميرا…' });
    var flash = h('div', { cls: 'flash' });
    var counter = h('div', { cls: 'count' });
    var shutter = h('button', { cls: 'shutter', type: 'button', 'aria-label': 'تصوير' });
    var cam = h('div', { cls: 'cam' }, [video, camMsg, flash, counter, shutter]);
    var thumbs = h('div', { cls: 'thumbs' });
    var fileIn = h('input', { type: 'file', accept: 'image/*', multiple: true, style: 'display:none' });
    var drawThumbs = function () {
      clear(thumbs);
      counter.textContent = F.photos.length + ' / ' + C.LIMITS.photosMax;
      shutter.disabled = F.photos.length + pending >= C.LIMITS.photosMax;
      F.photos.forEach(function (ph, i) {
        thumbs.appendChild(h('button', { cls: 'ph' + (i === 0 ? ' main' : ''), type: 'button', 'aria-label': 'الصورة ' + (i + 1), onclick: function () { photoMenu(i); } }, [
          h('img', { src: ph.url, alt: '' }), h('span', { cls: 'n', text: i === 0 ? 'الرئيسية' : String(i + 1) })]));
      });
    };
    var addPhoto = function (res) {
      return res.blob.arrayBuffer().then(function (ab) {
        var rec = { id: C.uuid(), owner: 'draft:' + F.draftKey, draft: F.draftKey, blob: res.blob, type: res.blob.type, size: res.blob.size,
          crc: X.crc32(new Uint8Array(ab)), w: res.w, h: res.h, createdAt: Date.now() };
        return D.put('photos', rec).then(function () {
          F.photos.push({ id: rec.id, url: URL.createObjectURL(rec.blob), size: rec.size, type: rec.type, isNew: true });
          drawThumbs(); saveDraft();
          thumbs.scrollLeft = thumbs.scrollWidth * (document.dir === 'rtl' ? -1 : 1);
        });
      });
    };
    var enqueue = function (job) {
      if (F.photos.length + pending >= C.LIMITS.photosMax) { toast('أقصى ' + C.LIMITS.photosMax + ' صورة للصنف'); return; }
      pending++; drawThumbs();
      queue = queue.then(job).then(addPhoto).catch(function (e) { toast(errMsg(e)); }).then(function () { pending--; drawThumbs(); });
    };
    shutter.addEventListener('click', function () {
      if (!CAM.active()) return toast('الكاميرا مش شغالة');
      flash.classList.add('on'); setTimeout(function () { flash.classList.remove('on'); }, 60);
      if (navigator.vibrate) try { navigator.vibrate(20); } catch (e) {}
      enqueue(function () { return CAM.capture(video); });
    });
    fileIn.addEventListener('change', function () {
      [].slice.call(fileIn.files || []).forEach(function (f) { enqueue(function () { return CAM.fromFile(f); }); });
      fileIn.value = '';
    });
    var startCam = function () {
      if (CAM.active()) { camMsg.style.display = 'none'; try { var pp = video.play(); if (pp && pp.catch) pp.catch(function () {}); } catch (e) {} return; }
      camMsg.style.display = ''; camMsg.textContent = 'جاري فتح الكاميرا…';
      CAM.start(video).then(function () { camMsg.style.display = 'none'; }).catch(function (e) { camMsg.textContent = errMsg(e); });
    };
    var photoMenu = function (i) {
      var ph = F.photos[i];
      var acts = [];
      if (i > 0) acts.push({ text: 'خليها الصورة الرئيسية', value: 'main' });
      if (i > 0) acts.push({ text: 'قدّمها خطوة', value: 'up', cls: 'ghost' });
      if (i < F.photos.length - 1) acts.push({ text: 'أخّرها خطوة', value: 'down', cls: 'ghost' });
      acts.push({ text: 'حذف الصورة', value: 'del', cls: 'danger' });
      acts.push({ text: 'رجوع', value: null, cls: 'ghost' });
      sheet('الصورة ' + (i + 1) + (i === 0 ? ' (الرئيسية)' : ''), [h('img', { cls: 'preview', src: ph.url, alt: '' }), h('div', { cls: 'muted small', style: 'margin-top:6px', text: 'الحجم ' + fmtSize(ph.size) })], acts).then(function (a) {
        if (!a) return;
        var arr = F.photos;
        if (a === 'main') arr.unshift(arr.splice(i, 1)[0]);
        else if (a === 'up') arr.splice(i - 1, 0, arr.splice(i, 1)[0]);
        else if (a === 'down') arr.splice(i + 1, 0, arr.splice(i, 1)[0]);
        else if (a === 'del') {
          arr.splice(i, 1); URL.revokeObjectURL(ph.url);
          if (ph.isNew) D.del('photos', ph.id); else F.removed.push(ph.id);
        }
        drawThumbs(); saveDraft();
      });
    };

    /* ----- الحقول الأساسية (بالترتيب: الأهم فوق) ----- */
    var hasV = function () { return F.variants.length > 0; };
    var req = function (k) { return C.isReq(k); };
    var refs = {}; // خانات جدول الأسعار: "قايمة|وحدة" → input
    var units = function () { return C.itemUnits({ unit: F.f.unit, extra: F.extra }); };
    var unitNames = function () { return units().map(function (u) { return u.name; }); };
    var retailL = S.lists.priceLists.filter(function (l) { return l.kind === 'RETAIL'; })[0];
    var wholeL = S.lists.priceLists.filter(function (l) { return l.kind === 'WHOLESALE'; })[0];
    // سعر القطاعي والجملة فوق = خانة الوحدة الأساسية في قايمتهم
    var linkOf = function (listName, u) {
      if (!u || !u.base) return '';
      if (retailL && listName === retailL.name) return 'retail';
      if (wholeL && listName === wholeL.name) return 'wholesale';
      return '';
    };
    var cellVal = function (listName, u) { var l = linkOf(listName, u); return l ? F.f[l] : F.prices[listName + '|' + u.name]; };
    var setCell = function (listName, u, v, fromUser) {
      var key = listName + '|' + u.name, l = linkOf(listName, u);
      if (l) F.f[l] = v; else if (String(v).trim()) F.prices[key] = v; else delete F.prices[key];
      if (fromUser) { if (String(v).trim()) F.manual[key] = 1; else delete F.manual[key]; }
      if (refs[key] && refs[key] !== document.activeElement) refs[key].value = v === undefined || v === null ? '' : String(v);
      if (l === 'retail' && topRetail !== document.activeElement) topRetail.value = v || '';
      if (l === 'wholesale' && topWhole !== document.activeElement) topWhole.value = v || '';
    };
    var r2 = function (n) { return String(Math.round(n * 100) / 100); };
    // التوزيع: سعر وحدة ← سعر الوحدة الأساسية ← باقي الوحدات بالنسبة (اللي اتعدل باليد مايتغيرش)
    var spread = function (listName, from) {
      var v = C.num(cellVal(listName, from));
      units().forEach(function (u) {
        if (u.name === from.name || F.manual[listName + '|' + u.name]) return;
        setCell(listName, u, v > 0 ? r2(v / from.factor * u.factor) : '', false);
      });
    };
    var respread = function () { // بعد إضافة/تعديل وحدة: نملا من الأساسية أو من أول سعر متكتب
      S.lists.priceLists.forEach(function (l) {
        var us = units(), src = us.filter(function (u) { return C.num(cellVal(l.name, u)) > 0 && (u.base || F.manual[l.name + '|' + u.name]); })[0];
        if (src) spread(l.name, src);
      });
    };
    var onTop = function (k) { return function (v) {
      F.f[k] = v; var L = k === 'retail' ? retailL : wholeL, b = units()[0];
      if (L && b) { F.manual[L.name + '|' + b.name] = 1; setCell(L.name, b, v, false); spread(L.name, b); }
      saveDraft();
    }; };
    var topRetail = input(F.f.retail, { mode: 'decimal', onInput: onTop('retail'), dir: 'ltr' });
    var topWhole = input(F.f.wholesale, { mode: 'decimal', onInput: onTop('wholesale'), dir: 'ltr' });

    var unitSel = function (val, cb, empty) { return select(unitNames(), val, cb, empty); };
    var qtyIn = input(F.f.qty, { mode: 'decimal', onInput: set('qty'), dir: 'ltr' });
    var qtyField = field('الكمية', qtyIn, { req: req('qty'), hint: hasV() ? 'الكمية بتتكتب لكل لون/مقاس تحت.' : 'الموجود في المخزن ده.' });
    var qtyUnitBox = h('div');
    var drawQtyUnit = function () {
      clear(qtyUnitBox);
      if (F.f.qtyUnit && unitNames().indexOf(F.f.qtyUnit) === -1) F.f.qtyUnit = '';
      qtyUnitBox.appendChild(field('الكمية بـ', unitSel(F.f.qtyUnit || (units()[0] || {}).name || '', function (v) { F.f.qtyUnit = v === (units()[0] || {}).name ? '' : v; saveDraft(); })));
    };
    var invDl = h('datalist', { id: 'inv-' + F.id }, S.lists.drafts.map(function (d) { return h('option', { value: d.no, label: d.supplier + ' · ' + d.lines + ' سطر' }); }));
    var invIn = input(F.f.invoice, { ph: 'اختياري', max: 40, dir: 'auto', onInput: function (v) {
      F.f.invoice = v;
      var d = S.lists.drafts.filter(function (x) { return C.nameKey(x.no) === C.nameKey(v); })[0];
      if (d && !F.f.supplier) { F.f.supplier = d.supplier; supSel.value = d.supplier; }
      saveDraft();
    } });
    invIn.setAttribute('list', 'inv-' + F.id);
    var supSel = select(S.lists.suppliers, F.f.supplier, set('supplier'), '— من غير مورد —');
    var yesNo = function (k, after) {
      var box = h('div', { cls: 'seg', role: 'group' });
      [[C.YES, 'نعم'], [C.NO, 'لا']].forEach(function (o) {
        var b = h('button', { type: 'button', cls: F.f[k] === o[0] ? 'on' : '', text: o[1], onclick: function () {
          F.f[k] = F.f[k] === o[0] ? '' : o[0];
          [].forEach.call(box.children, function (x) { x.classList.remove('on'); }); if (F.f[k]) b.classList.add('on');
          saveDraft(); if (after) after();
        } });
        box.appendChild(b);
      });
      return box;
    };
    var wholeBox = h('div');
    var drawWhole = function () { wholeBox.style.display = F.f.sellWholesale === C.YES ? '' : 'none'; };
    wholeBox.appendChild(field('سعر الجملة', topWhole, { req: true, hint: 'بالوحدة الأساسية. باقي الوحدات بتتحسب في «الوحدات والأسعار».' }));
    var baseSel = select(S.lists.kinds, F.f.unit, function (v) { F.f.unit = v; afterUnits(); }, '— اختار —');
    var main = h('div', { cls: 'card' }, [
      field('اسم الصنف', input(F.f.name, { onInput: set('name'), max: C.LIMITS.nameMax, enter: 'next' }), { req: true }),
      h('div', { cls: 'grid2', style: 'margin-top:12px' }, [
        field('التصنيف', select(S.lists.categories, F.f.category, set('category'), '— اختار —'), { req: req('category') }),
        field('الوحدة الأساسية', baseSel, { req: req('unit') }),
        field('سعر البيع (قطاعي)', topRetail, { req: req('retail') }),
        field('سعر التكلفة', input(F.f.cost, { mode: 'decimal', onInput: set('cost'), dir: 'ltr' }), { req: req('cost') }),
        qtyField, qtyUnitBox,
        field('فاتورة المشتريات', h('div', {}, [invIn, invDl]), { hint: 'رقم فاتورة المورد. الأصناف اللي بنفس الرقم بتتجمع على مسودة فاتورة واحدة في السيستم.' }),
        field('المورد', supSel)
      ]),
      h('div', { cls: 'grid2', style: 'margin-top:12px' }, [field('يباع بالجملة', yesNo('sellWholesale', drawWhole)), field('يظهر في المعرض', yesNo('gallery'))]),
      wholeBox
    ]);
    drawWhole();
    var syncQty = function () {
      qtyIn.disabled = hasV();
      if (hasV()) { qtyIn.value = ''; F.f.qty = ''; }
      qtyField.querySelector('small').textContent = hasV() ? 'الكمية بتتكتب لكل لون/مقاس تحت.' : 'الموجود في المخزن ده.';
    };

    /* ----- الوحدات والأسعار ----- */
    var unitBox = h('div'), defBox = h('div', { cls: 'grid2', style: 'margin-top:12px' }), priceBox = h('div', { cls: 'ptable-wrap' });
    var drawUnits = function () {
      clear(unitBox);
      var b = F.f.unit || 'قطعة';
      F.extra.forEach(function (u, i) {
        var nm = h('div', { cls: 'muted small', text: C.num(u.factor) >= 2 && u.kind ? '= ' + C.unitName(u.kind, u.factor, b) : '' });
        unitBox.appendChild(h('div', { cls: 'variant' }, [
          h('div', { cls: 'head' }, [h('span', { text: 'وحدة إضافية ' + (i + 1) }), h('button', { cls: 'linkbtn', type: 'button', text: 'حذف', onclick: function () {
            var old = C.unitName(u.kind, u.factor, b);
            Object.keys(F.prices).concat(Object.keys(F.manual)).forEach(function (k) { if (k.slice(k.indexOf('|') + 1) === old) { delete F.prices[k]; delete F.manual[k]; } });
            F.extra.splice(i, 1); afterUnits();
          } })]),
          h('div', { cls: 'grid2' }, [
            field('الوحدة', select(S.lists.kinds.filter(function (k) { return k !== F.f.unit; }), u.kind, function (v) { u.kind = v; afterUnits(); }, '— اختار —')),
            field('فيها كام ' + b, input(u.factor, { mode: 'numeric', dir: 'ltr', ph: '24', onInput: function (v) { u.factor = v; nm.textContent = C.num(v) >= 2 && u.kind ? '= ' + C.unitName(u.kind, v, b) : ''; afterUnits(true); } }))
          ]), nm
        ]));
      });
      unitBox.appendChild(h('div', { style: 'margin-top:10px' }, btn('إضافة وحدة (كرتونة، دستة…)', function () {
        if (F.extra.length >= 8) return toast('أقصى 8 وحدات');
        F.extra.push({ kind: '', factor: '' }); afterUnits();
      }, 'ghost small', 'plus')));
    };
    var drawDefaults = function () {
      clear(defBox);
      ['defSale', 'defPurchase'].forEach(function (k) { if (F.f[k] && unitNames().indexOf(F.f[k]) === -1) F.f[k] = ''; });
      if (units().length < 2) return;
      defBox.appendChild(field('وحدة البيع الافتراضية', unitSel(F.f.defSale, set('defSale'), '— الأساسية —')));
      defBox.appendChild(field('وحدة الشراء الافتراضية', unitSel(F.f.defPurchase, set('defPurchase'), '— الأساسية —')));
    };
    var drawPrices = function () {
      clear(priceBox); refs = {};
      var us = units(), lists = S.lists.priceLists;
      if (!lists.length || !us.length) { priceBox.appendChild(h('div', { cls: 'muted small', text: 'حدّث القوايم من الإعدادات علشان قوايم الأسعار تظهر هنا.' })); return; }
      var head = h('tr', {}, [h('th', { text: '' })].concat(us.map(function (u) { return h('th', { text: u.name }); })));
      var rows = lists.map(function (l) {
        return h('tr', {}, [h('th', { text: l.name + (l.kind === 'RETAIL' ? ' (قطاعي)' : l.kind === 'WHOLESALE' ? ' (جملة)' : '') })].concat(us.map(function (u) {
          var key = l.name + '|' + u.name, cur = cellVal(l.name, u);
          var el = input(cur, { mode: 'decimal', dir: 'ltr', onInput: function (v) { setCell(l.name, u, v, true); spread(l.name, u); el.classList.add('manual'); saveDraft(); } });
          if (F.manual[key]) el.classList.add('manual');
          refs[key] = el;
          return h('td', {}, el);
        })));
      });
      priceBox.appendChild(h('table', { cls: 'ptable' }, [h('thead', {}, head), h('tbody', {}, rows)]));
      priceBox.appendChild(h('div', { cls: 'muted small', style: 'margin-top:6px', text: 'اكتب سعر أي وحدة والباقي بيتحسب بالنسبة (كرتونة 24 بـ 24 = القطعة بـ 1). أي سعر تقدر تعدله بإيدك.' }));
    };
    var afterUnits = function (soft) {
      if (!soft) drawUnits();
      respread(); drawDefaults(); drawQtyUnit(); drawPrices(); saveDraft();
    };
    var unitsCard = h('details', { cls: 'more', open: !!(F.extra.length || Object.keys(F.prices).length) || null }, [
      h('summary', { text: 'الوحدات والأسعار' }),
      h('div', { cls: 'body' }, [
        h('div', { cls: 'muted small', text: 'الوحدة الإضافية = اسم من «أسماء الوحدات» في السيستم + فيها كام وحدة أساسية. لو المقاس ده مش موجود السيستم بيعمله لوحده لما المدير يعتمد. الباركود بيتعمل لكل وحدة من السيستم.' }),
        unitBox, defBox, h('h3', { text: 'الأسعار', style: 'margin-top:14px' }), priceBox
      ])
    ]);
    drawUnits(); drawDefaults(); drawQtyUnit(); drawPrices();

    /* ----- بيانات إضافية ----- */
    var seg = function (k) {
      var box = h('div', { cls: 'seg', role: 'group' });
      [['', 'مش محدد'], [C.YES, 'نعم'], [C.NO, 'لا']].forEach(function (o) {
        var b = h('button', { type: 'button', cls: F.f[k] === o[0] ? 'on' : '', text: o[1], onclick: function () {
          F.f[k] = o[0]; [].forEach.call(box.children, function (x) { x.classList.remove('on'); }); b.classList.add('on'); saveDraft();
        } });
        box.appendChild(b);
      });
      return box;
    };
    var varBox = h('div');
    var drawVariants = function () {
      clear(varBox);
      F.variants.forEach(function (v, i) {
        var sw = h('span', { cls: 'swatch', style: /^#?[0-9A-Fa-f]{6}$/.test(v.color || '') ? 'background:#' + String(v.color).replace('#', '') : 'background:transparent' });
        var colorIn = input(v.color, { ph: '#C0392B', dir: 'ltr', max: 7, onInput: function (x) { v.color = x; sw.style.background = /^#?[0-9A-Fa-f]{6}$/.test(x) ? '#' + x.replace('#', '') : 'transparent'; saveDraft(); } });
        varBox.appendChild(h('div', { cls: 'variant' }, [
          h('div', { cls: 'head' }, [h('span', { text: 'لون / مقاس ' + (i + 1) }), h('button', { cls: 'linkbtn', type: 'button', text: 'حذف', onclick: function () { F.variants.splice(i, 1); drawVariants(); syncQty(); saveDraft(); } })]),
          h('div', { cls: 'grid2' }, [
            field('الاسم', input(v.name, { ph: 'أحمر أو XL', max: C.LIMITS.variantNameMax, onInput: function (x) { v.name = x; saveDraft(); } }), { req: true }),
            field('الكمية', input(v.qty, { mode: 'decimal', dir: 'ltr', onInput: function (x) { v.qty = x; saveDraft(); } })),
            field('كود اللون (اختياري)', h('div', { cls: 'row' }, [colorIn, sw])),
            field('كود المورد لده (اختياري)', input(v.supplierCode, { dir: 'ltr', max: C.LIMITS.supCodeMax, onInput: function (x) { v.supplierCode = x; saveDraft(); } }))
          ]),
          v.barcode ? h('div', { cls: 'muted small ltr', style: 'margin-top:6px', text: v.barcode }) : null
        ]));
      });
      varBox.appendChild(h('div', { style: 'margin-top:10px' }, btn('إضافة لون أو مقاس', function () {
        if (F.variants.length >= C.LIMITS.variantsMax) return toast('أقصى ' + C.LIMITS.variantsMax + ' لون/مقاس');
        if (!F.variants.length && C.num(F.f.qty) > 0) F.variants.push({ vid: C.uuid(), name: '', color: '', qty: F.f.qty, supplierCode: '', barcode: '' });
        else F.variants.push({ vid: C.uuid(), name: '', color: '', qty: '', supplierCode: '', barcode: '' });
        drawVariants(); syncQty(); saveDraft();
      }, 'ghost small', 'plus')));
    };
    drawVariants();
    var more = h('details', { cls: 'more', open: hasV() || !!F.f.supplierCode || null }, [
      h('summary', { text: 'بيانات إضافية' }),
      h('div', { cls: 'body' }, [
        h('div', { cls: 'grid2' }, [
          field('كود الصنف عند المورد', input(F.f.supplierCode, { onInput: set('supplierCode'), max: C.LIMITS.supCodeMax, dir: 'ltr' }), { hint: 'بيتسجل مع المورد اللي فوق.' }),
          field('حد الطلب', input(F.f.minQty, { mode: 'decimal', dir: 'ltr', onInput: set('minQty') }))
        ]),
        field('الوصف', (function () { var t = h('textarea', { rows: 3 }); t.value = F.f.description || ''; t.addEventListener('input', function () { F.f.description = t.value; saveDraft(); }); return t; })()),
        h('hr', { cls: 'sep' }),
        h('h3', { text: 'ألوان أو مقاسات' }),
        h('div', { cls: 'muted small', text: 'لو الصنف ليه ألوان أو مقاسات، ضيف كل واحد هنا بكميته. صور الصنف بتتربط بالصنف كله.' }),
        varBox
      ])
    ]);
    syncQty();

    /* ----- الحفظ ----- */
    var doSave = function (again) {
      if (saving) return;
      clear(errBox);
      var it = { name: C.str(F.f.name) };
      FIELDS.forEach(function (k) { it[k] = typeof F.f[k] === 'string' ? F.f[k].trim() : F.f[k]; });
      it.variants = F.variants.map(function (v) { return { vid: v.vid || C.uuid(), name: C.str(v.name), color: C.str(v.color), qty: C.str(v.qty), supplierCode: C.str(v.supplierCode), barcode: v.barcode || '' }; });
      it.photoIds = F.photos.map(function (x) { return x.id; });
      it.extra = F.extra.filter(function (u) { return C.str(u.kind) || C.str(u.factor); }).map(function (u) { return { kind: C.str(u.kind), factor: C.num(u.factor) }; });
      it.units = C.itemUnits(it).filter(function (u) { return !u.base; }).map(function (u) { return u.name; }).join(', ');
      var okU = {}; C.itemUnits(it).forEach(function (u) { okU[u.name] = 1; });
      it.prices = {}; it.manual = {};
      Object.keys(F.prices).forEach(function (k) { if (okU[k.slice(k.indexOf('|') + 1)] && C.str(F.prices[k])) it.prices[k] = C.str(F.prices[k]); });
      Object.keys(F.manual).forEach(function (k) { if (it.prices[k] !== undefined) it.manual[k] = 1; });
      if (it.sellWholesale !== C.YES) it.wholesale = it.wholesale && wholeL ? it.wholesale : '';
      var errs = C.validateItem(it, { categories: S.lists.categories, suppliers: S.lists.suppliers, kinds: S.lists.kinds, photoSizes: F.photos.map(function (x) { return x.size; }) });
      var nk = C.nameKey(it.name), dup = others.filter(function (o) { return C.nameKey(o.name) === nk; })[0];
      if (nk && dup) errs.push('فيه صنف تاني بنفس الاسم في الجردة دي. لو ده لون أو مقاس منه، افتح الصنف التاني وضيفه في «ألوان أو مقاسات».');
      if (nk && S.lists.names[nk]) errs.push('فيه صنف بنفس الاسم في السيستم. الأداة للأصناف الجديدة بس: غيّر الاسم لو ده صنف تاني.');
      if (pending) errs.push('استنى ثانية لحد ما الصور تتحفظ');
      if (errs.length) { errBox.appendChild(alertBox('err', 'مايتحفظش قبل ما تصلّح:', errs)); window.scrollTo({ top: 0, behavior: 'smooth' }); return; }
      saving = true;
      // الباركود: موجود يفضل زي ما هو، والجديد ياخد أرقام من العداد
      var oldBc = item ? item.barcode || '' : '';
      if (it.variants.length) {
        if (oldBc && !it.variants.some(function (v) { return v.barcode === oldBc; }) && !it.variants[0].barcode) it.variants[0].barcode = oldBc;
      } else {
        it.barcode = oldBc || (item && item.variants && item.variants[0] && item.variants[0].barcode) || '';
      }
      var need = it.variants.length ? it.variants.filter(function (v) { return !v.barcode; }).length : (it.barcode ? 0 : 1);
      var first = Promise.resolve(0);
      if (need) first = D.reserveCounter(need);
      first.then(function (start) {
        var n = 0;
        if (it.variants.length) it.variants.forEach(function (v) { if (!v.barcode) v.barcode = C.makeBarcode(S.deviceCode, start + n++); });
        else if (!it.barcode) it.barcode = C.makeBarcode(S.deviceCode, start);
        if (!it.variants.length) delete it.variants;
        var firstPhoto = F.photos[0];
        return (firstPhoto && (!item || !item.thumb || (item.photoIds || [])[0] !== firstPhoto.id) ? D.get('photos', firstPhoto.id).then(function (ph) { return ph ? makeThumb(ph.blob) : null; }) : Promise.resolve(item && firstPhoto ? item.thumb : null)).then(function (thumb) {
          var rec = Object.assign({}, item || {}, it, { id: F.id, countId: count.id, thumb: thumb || null, updatedAt: Date.now(), updatedBy: S.user.name });
          if (!item) { rec.createdAt = Date.now(); rec.createdBy = S.user.name; }
          if (!rec.variants) rec.variants = [];
          if (rec.variants.length) rec.barcode = '';
          // أي حفظ = الصنف محتاج يترفع تاني. الصور اللي اترفعت قبل كده مابتتبعتش تاني.
          var old = (item && item.sync) || {};
          rec.sync = { status: 'new', error: '', saved: (old.saved || []).filter(function (id) { return rec.photoIds.indexOf(id) !== -1; }), intakeId: old.intakeId || '', at: Date.now() };
          return D.saveItem(rec, F.photos.filter(function (x) { return x.isNew; }).map(function (x) { return x.id; }), F.removed);
        });
      }).then(function () {
        clearTimeout(dTimer);
        return D.kvDel('draft:' + count.id);
      }).then(function () {
        S.sticky[count.id] = { category: it.category, supplier: it.supplier, invoice: it.invoice, unit: it.unit };
        toast('اتحفظ «' + it.name + '»');
        if (again) go('item', { countId: count.id }, true); else back();
      }).catch(function (e) { saving = false; errBox.appendChild(alertBox('err', errMsg(e))); });
    };
    var cancel = function () {
      var discard = function () {
        clearTimeout(dTimer);
        F.photos.forEach(function (x) { if (x.isNew) D.del('photos', x.id); });
        F.removed = [];
        D.kvDel('draft:' + count.id).then(function () { F.cancelled = true; back(); });
      };
      if (!dirty()) return discard();
      confirmBox(F.isNew ? 'تلغي الصنف ده؟' : 'تلغي التعديلات؟', F.isNew ? 'البيانات والصور اللي اتصورت للصنف ده هتتمسح.' : 'الصنف هيرجع زي ما كان قبل التعديل.', 'إلغاء ومسح', true).then(function (ok) { if (ok) discard(); });
    };
    var delItem = function () {
      var onServer = syncStatus(item) === 'PENDING';
      confirmBox('مسح الصنف؟', 'الصنف «' + (item.name || '') + '» وصوره هيتمسحوا من الجردة.' + (onServer ? ' الصنف ده اترفع ومستني المراجعة: المسح من الموبايل مش بيشيله من السيستم، قول للمدير يرفضه.' : ''), 'مسح الصنف', true).then(function (ok) {
        if (!ok) return;
        F.photos.forEach(function (x) { if (x.isNew) D.del('photos', x.id); });
        clearTimeout(dTimer);
        Promise.all([D.deleteItem(item), D.kvDel('draft:' + count.id)]).then(function () { F.cancelled = true; toast('اتمسح الصنف'); back(); });
      });
    };

    var onVis = function () {
      if (document.hidden) CAM.stop();
      else if (S.stack.length && S.stack[S.stack.length - 1].name === 'item') { camMsg.style.display = ''; startCam(); }
    };
    document.addEventListener('visibilitychange', onVis);
    S.leave = function (next) {
      document.removeEventListener('visibilitychange', onVis);
      if (next !== 'item') CAM.stop();
      F.photos.forEach(function (x) { URL.revokeObjectURL(x.url); });
      if (!F.cancelled && !saving && dirty()) { clearTimeout(dTimer); D.kvSet('draft:' + count.id, { itemId: F.isNew ? '' : F.id, draftKey: F.draftKey, f: F.f, variants: F.variants, extra: F.extra, prices: F.prices, manual: F.manual, photoIds: F.photos.map(function (x) { return x.id; }), removed: F.removed, at: Date.now() }); }
    };

    $app.appendChild(bar(F.isNew ? 'صنف جديد' : 'تعديل صنف', count.storeName, { onBack: back, right: item ? [h('button', { type: 'button', 'aria-label': 'مسح الصنف', onclick: delItem }, icon('trash'))] : [] }));
    $app.appendChild(page([
      F.restored ? alertBox('info', 'رجّعتلك البيانات والصور اللي ما اتحفظتش.') : null,
      errBox,
      h('div', {}, [cam, thumbs, h('div', { cls: 'row', style: 'justify-content:space-between' }, [
        h('span', { cls: 'muted small', text: 'كل ضغطة على الزرار الأبيض = صورة. الأولى هي الرئيسية، واضغط على أي صورة لترتيبها أو حذفها.' }),
        h('button', { cls: 'linkbtn', type: 'button', text: 'إضافة من الصور', onclick: function () { fileIn.click(); } })]), fileIn]),
      main, unitsCard, more,
      item ? h('div', { cls: 'muted small ltr center', text: C.rowsOf(item).map(function (x) { return x.barcode; }).filter(Boolean).join('  ') }) : null
    ]));
    $app.appendChild(h('div', { cls: 'actions' }, [
      btn('حفظ وصنف جديد', function () { doSave(true); }, '', 'plus'),
      btn('حفظ', function () { doSave(false); }, 'ghost', 'check'),
      btn('إلغاء', cancel, 'ghost')
    ]));
    drawThumbs();
    startCam();
  }

  /* ===================== إنهاء الجرد ===================== */

  /** الملف الاحتياطي: الأصناف اللي ماترفعتش مباشرة بس (اللي اترفعت أو اترفضت مالهاش مكان في الملف). */
  function inFile(it) { var k = syncStatus(it); return k === 'file' || k === 'new' || k === 'error'; }
  function loadPackageData(countId) {
    return Promise.all([D.get('counts', countId), countItems(countId)]).then(function (r) {
      var count = r[0], all = r[1], items = all.filter(inFile);
      if (!count) throw new Error('الجردة دي مش موجودة');
      return Promise.all(items.map(function (it) { return D.photosOf(it.id); })).then(function (lists) {
        var photosByItem = {};
        items.forEach(function (it, i) {
          var byId = {}; lists[i].forEach(function (p) { byId[p.id] = p; });
          photosByItem[it.id] = (it.photoIds || []).map(function (id) { return byId[id]; }).filter(Boolean);
        });
        return { count: count, items: items, photos: photosByItem, skipped: all.length - items.length };
      });
    });
  }

  SCREENS.finish = function (p) {
    return loadPackageData(p.id).then(function (P) {
      var count = P.count, items = P.items;
      if (count.status === 'done') return go('done', { id: count.id }, true);
      var problems = C.validateBatch(items, { categories: S.lists.categories, suppliers: S.lists.suppliers, photoSizesOf: function (it) { return P.photos[it.id].map(function (x) { return x.size; }); } });
      items.forEach(function (it) {
        if ((it.photoIds || []).length !== P.photos[it.id].length) {
          var e = problems.filter(function (x) { return x.item === it; })[0];
          if (!e) { e = { item: it, errors: [] }; problems.push(e); }
          e.errors.push('فيه صورة ناقصة من الصنف ده. افتحه واحفظه تاني');
        }
      });
      var nPhotos = items.reduce(function (s, it) { return s + P.photos[it.id].length; }, 0);
      var nRows = items.reduce(function (s, it) { return s + C.rowsOf(it).length; }, 0);
      var nFolders = Math.max(1, C.photoFolders(items.map(function (it) { return P.photos[it.id]; })).length);
      var bytes = items.reduce(function (s, it) { return s + P.photos[it.id].reduce(function (a, x) { return a + x.size; }, 0); }, 0);
      $app.appendChild(bar('ملف احتياطي', count.storeName));
      var body = [h('p', { cls: 'muted small', text: 'الملف ده للطوارئ بس (لو الربط المباشر مش شغال): ملف Excel والصور، بيترفعوا من «الاستيراد والتصدير» في السيستم. الأصناف اللي في الملف مش هتترفع مباشرة بعد كده.' })];
      if (P.skipped) body.push(alertBox('info', P.skipped + ' صنف اترفعوا مباشرة (أو اترفضوا) ومش هيدخلوا الملف.'));
      if (!items.length) body.push(alertBox('warn', 'مفيش أصناف محتاجة ملف.'));
      else if (problems.length) {
        body.push(alertBox('err', problems.length + ' صنف محتاجين تصليح قبل إنهاء الجرد. اضغط على الصنف وصلّحه.'));
        var box = h('div', { cls: 'list' });
        problems.forEach(function (pr) {
          box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { openItem(count.id, pr.item.id); } }, [
            h('div', { cls: 'grow' }, [h('div', { cls: 't', text: pr.item.name || '(من غير اسم)' }), h('ul', { cls: 's', style: 'margin:4px 0 0;padding-inline-start:18px' }, pr.errors.map(function (x) { return h('li', { text: x }); }))])]));
        });
        body.push(box);
      } else {
        body.push(h('div', { cls: 'card' }, [h('h2', { text: 'الجردة جاهزة' }), h('dl', { cls: 'kv' }, [
          h('dt', { text: 'المخزن' }), h('dd', { text: count.storeName }),
          h('dt', { text: 'الأصناف' }), h('dd', { text: items.length + ' صنف في ' + nRows + ' صف' }),
          h('dt', { text: 'الصور' }), h('dd', { text: nPhotos + ' صورة (' + fmtSize(bytes) + ')' + (nFolders > 1 ? ' في ' + nFolders + ' فولدرات' : '') }),
          h('dt', { text: 'الملف' }), h('dd', { text: 'ملف واحد مضغوط فيه ملف Excel وفولدر الصور' })]),
          h('p', { cls: 'muted small', text: 'بعد الإنهاء الجردة بتتقفل، وتقدر تنزّل الملف تاني أو تفتحها للتعديل من شاشتها.' })]));
      }
      $app.appendChild(page(body));
      if (items.length && !problems.length) {
        var prog = h('div');
        $app.querySelector('main').appendChild(prog);
        var b = btn('قفل الجردة وتجهيز الملف', function () {
          b.disabled = true; clear(prog);
          var bar2 = h('i'), label = h('div', { cls: 'muted small', text: 'جاري تجهيز الملف…' });
          prog.appendChild(h('div', { cls: 'card' }, [label, h('div', { cls: 'progress' }, bar2)]));
          var when = new Date();
          buildPackage(P, when, function (x) { bar2.style.width = Math.round(x * 100) + '%'; }).then(function (pkg) {
            count.status = 'done'; count.finishedAt = when.getTime(); count.exportStamp = when.getTime(); count.zipName = pkg.name;
            count.stats = { items: items.length, rows: nRows, photos: nPhotos };
            return D.put('counts', count).then(function () {
              return Promise.all(items.map(function (it) { it.exportedAt = when.getTime(); return D.put('items', it); }));
            }).then(function () { S.pkg = { countId: count.id, blob: pkg.blob, name: pkg.name }; go('done', { id: count.id }, true); });
          }).catch(function (e) { b.disabled = false; clear(prog); prog.appendChild(alertBox('err', errMsg(e))); });
        }, 'block', 'check');
        $app.appendChild(h('div', { cls: 'actions' }, b));
      }
    });
  };

  function buildPackage(P, when, onProgress) {
    var count = P.count, items = P.items;
    var files = C.buildFiles(items, count.storeName);
    var entries = [];
    var nPhotos = 0;
    files.forEach(function (rows, i) {
      var summary = [['البيان', 'القيمة'], ['المخزن', count.storeName], ['اللي جرد', count.userName || ''], ['بداية الجردة', fmtDate(count.startedAt)],
        ['نهاية الجردة', fmtDate(when.getTime())], ['كود الجهاز', count.deviceCode || S.deviceCode], ['عدد الأصناف في الملف ده', items.filter(function (it) { return rows.some(function (r, k) { return k > 0 && r[5] === C.rowsOf(it)[0].barcode; }); }).length],
        ['عدد الصفوف', rows.length - 1], ['الملف', (i + 1) + ' من ' + files.length], ['ملاحظة', 'السيستم بيقرا الورقة الأولى بس. الورقة دي للمراجعة.']];
      entries.push({ name: C.itemsFileName(when, i + 1, files.length), data: X.writeXlsx([{ name: 'الأصناف', rows: rows }, { name: 'بيانات الجردة', rows: summary }]) });
    });
    var groups = items.map(function (it) {
      var ps = P.photos[it.id], names = C.photoNames(it, ps.map(function (x) { return x.type; }));
      nPhotos += ps.length;
      return ps.map(function (ph, k) { return { name: names[k], ph: ph }; });
    });
    C.photoFolders(groups).forEach(function (folder, fi) {
      folder.forEach(function (x) { entries.push({ name: C.photoFolderName(fi) + '/' + x.name, data: x.ph.blob, size: x.ph.size, crc: x.ph.crc }); });
    });
    entries.push({ name: 'خطوات_الرفع.txt', data: new TextEncoder().encode('﻿' + uploadStepsText(files.length, C.photoFolders(groups).length)) });
    if (onProgress) onProgress(0.5);
    return new Promise(function (res) { setTimeout(res, 30); }).then(function () {
      var blob = X.zipBlob(entries, when);
      if (onProgress) onProgress(1);
      return { blob: blob, name: C.countZipName(count.storeName, when), photos: nPhotos };
    });
  }
  function uploadStepsText(nFiles, nFolders) {
    return [
      'خطوات رفع الجردة على السيستم',
      '',
      '1) فك الملف المضغوط على الكمبيوتر.',
      '2) في السيستم: اتأكد إن التصنيفات والموردين والمخازن والوحدات موجودين بنفس الأسماء.',
      '3) افتح «الاستيراد والتصدير» ← مربع «الأصناف بكل بياناتها والرصيد الافتتاحي».',
      '   ارفع ملف الأصناف' + (nFiles > 1 ? ' (كل ملف لوحده بالترتيب)' : '') + '، راجع الفحص، صحّح أي خطأ، وبعدين اضغط «حفظ».',
      '4) بعد ما الأصناف تتحفظ: في مربع «رفع صور الأصناف بالجملة» اختار كل الصور اللي في فولدر صور_1' + (nFolders > 1 ? '، وبعدين صور_2 وهكذا (كل فولدر لوحده)' : '') + '.',
      '',
      'مهم:',
      '- ارفع الأصناف الأول وبعدين الصور، لأن الصور بتتربط بالصنف عن طريق الباركود.',
      '- ماترفعش نفس الصور مرتين: السيستم هيضيفها تاني للصنف.',
      '- الصنف اللي اسمه موجود في السيستم قبل كده بيتخطى، ورصيده مش بيتسجل.',
      '- الورقة التانية في ملف Excel (بيانات الجردة) للمراجعة بس، والسيستم مش بيقراها.'
    ].join('\r\n');
  }

  SCREENS.done = function (p) {
    return D.get('counts', p.id).then(function (count) {
      if (!count) throw new Error('الجردة دي مش موجودة');
      var box = h('div', { cls: 'stack' }), msg = h('div');
      var ready = function (pkg) {
        clear(box);
        var file = null;
        try { file = new File([pkg.blob], pkg.name, { type: 'application/zip' }); } catch (e) { file = null; }
        var canShare = !!(file && navigator.canShare && navigator.canShare({ files: [file] }));
        box.appendChild(h('div', { cls: 'card' }, [h('h2', { text: 'الملف جاهز' }), h('div', { cls: 'ltr small', style: 'word-break:break-all', text: pkg.name }), h('div', { cls: 'muted small', text: fmtSize(pkg.blob.size) })]));
        if (canShare) box.appendChild(btn('مشاركة الملف', function () {
          navigator.share({ files: [file], title: pkg.name }).catch(function (e) { if (e && e.name === 'AbortError') return; toast('المشاركة ماتمتش. استخدم «تنزيل الملف»'); });
        }, 'block', 'share'));
        box.appendChild(btn('تنزيل الملف', function () {
          var a = h('a', { href: URL.createObjectURL(pkg.blob), download: pkg.name }); document.body.appendChild(a); a.click();
          setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
          toast('اتنزّل الملف في التنزيلات');
        }, 'block ghost', 'download'));
        if (!canShare) box.appendChild(h('div', { cls: 'muted small', text: 'المتصفح ده مش بيشارك ملفات zip مباشرة. نزّل الملف، وبعدين ابعته من تطبيق «الملفات» على الموبايل.' }));
        box.appendChild(h('div', { cls: 'card' }, [h('h3', { text: 'بعد كده على السيستم' }), h('ol', { cls: 'steps' }, [
          h('li', { text: 'فك الملف على الكمبيوتر.' }),
          h('li', { text: 'من «الاستيراد والتصدير»: ارفع ملف الأصناف في مربع الأصناف، راجع الفحص، واضغط «حفظ».' }),
          h('li', { text: 'بعدها ارفع صور فولدر صور_1 في مربع «رفع صور الأصناف بالجملة» (وكل فولدر تاني لوحده لو فيه).' })])]));
      };
      $app.appendChild(bar('ملف الجردة', count.storeName, { onBack: function () { root('home'); } }));
      $app.appendChild(page([alertBox('ok', 'الجرد خلص. ' + ((count.stats && count.stats.items) || '') + ' صنف' + (count.stats ? ' و' + count.stats.photos + ' صورة' : '') + '.'), msg, box]));
      if (S.pkg && S.pkg.countId === count.id) return ready(S.pkg);
      box.appendChild(h('div', { cls: 'muted', text: 'جاري تجهيز الملف…' }));
      return loadPackageData(count.id).then(function (P) {
        return buildPackage(P, new Date(count.exportStamp || count.finishedAt || Date.now()));
      }).then(function (pkg) { S.pkg = { countId: count.id, blob: pkg.blob, name: pkg.name }; ready(S.pkg); })
        .catch(function (e) { clear(box); msg.appendChild(alertBox('err', errMsg(e))); });
    });
  };

  /* ===================== الرفع للسيستم ===================== */

  /** بيرفع الأصناف اللي لسه ماترفعتش (بتاعة جردة واحدة أو كلها). الرفع بيكمّل حتى لو المستخدم راح شاشة تانية. */
  function startPush(countId) {
    if (S.push) return Promise.resolve();
    if (!tokenValid(S.auth)) { authLost('مدة الدخول خلصت. ادخل تاني علشان ترفع (الأصناف محفوظة على الجهاز).'); return Promise.resolve(); }
    S.pushResult = null;
    return myItems().then(function (list) {
      var bad = 0, queue = [];
      var cand = list.filter(function (x) { return SY.needsPush(x.it) && (!countId || x.it.countId === countId); });
      return Promise.all(cand.map(function (x) { return D.photoMeta(x.it.id); })).then(function (metas) {
        cand.forEach(function (x, i) {
          var it = x.it, sizes = {}, byId = {};
          metas[i].forEach(function (m) { byId[m.id] = m; sizes[m.id] = m.size; });
          var errs = C.validateItem(it, { categories: S.lists.categories, suppliers: S.lists.suppliers, photoSizes: (it.photoIds || []).map(function (id) { return byId[id] ? byId[id].size : 0; }) });
          if ((it.photoIds || []).some(function (id) { return !byId[id]; })) errs.push('صورة ناقصة');
          if (errs.length) { bad++; return; }
          queue.push({ uuid: it.id, data: SY.itemData(it, x.count.storeName), purchase: SY.itemPurchase(it), photos: (it.photoIds || []).slice(), saved: ((it.sync && it.sync.saved) || []).slice(), bytes: sizes });
        });
        if (!queue.length) { S.pushResult = { msg: bad ? bad + ' صنف بياناتهم ناقصة. افتحهم وصلّحهم الأول.' : 'مفيش أصناف محتاجة رفع.', kind: bad ? 'err' : 'ok' }; render(); return; }
        S.push = { done: 0, total: queue.length, sent: 0, failed: 0, cancel: false, startedAt: Date.now(), bad: bad };
        render();
        return SY.push({
          url: S.apiUrl, token: S.auth.token, items: queue,
          batchItems: S.lists.batch, gapMs: S.lists.gap,
          loadPhoto: function (u, pid) { return D.get('photos', pid).then(function (ph) { return ph ? blobToDataUrl(ph.blob) : null; }); },
          isCancelled: function () { return S.push && S.push.cancel; },
          onProgress: function (p) { if (!S.push) return; S.push.done = p.done; S.push.sent = p.sent; S.push.failed = p.failed; drawPushProgress(); },
          onResult: function (q, res) {
            return D.get('items', q.uuid).then(function (it) {
              if (!it) return;
              var old = it.sync || {};
              it.sync = { status: res.ok ? (res.status || 'PENDING') : 'error', error: res.ok ? '' : (res.error || 'تعذّر الرفع'), saved: q.saved.slice(),
                intakeId: res.intake_id || old.intakeId || '', sku: res.sku || '', barcode: res.barcode || '', at: Date.now() };
              if (res.row) it.sync.error += ' (صف ' + res.row + ')';
              return D.put('items', it);
            });
          }
        }).then(function (r) {
          var sec = Math.round((Date.now() - S.push.startedAt) / 1000);
          S.push = null;
          var parts = [];
          if (r.sent) parts.push('اترفع ' + r.sent + ' صنف' + (S.lists.review ? ' ومستنيين مراجعة المدير' : ''));
          if (r.failed) parts.push(r.failed + ' صنف فيهم خطأ: افتحهم وصلّحهم وارفع تاني');
          if (bad) parts.push(bad + ' صنف بياناتهم ناقصة ماترفعوش');
          if (r.stopped === 'net') parts.push('النت قطع. دوس «رفع» تاني لما النت يرجع، والأداة هتكمّل من مكان ما وقفت.');
          if (r.stopped === 'cancel') parts.push('وقفت الرفع. الباقي (' + (r.left || 0) + ' صنف) هيترفع لما تدوس «رفع» تاني.');
          if (r.stopped === 'denied' || r.stopped === 'config') parts.push(r.error);
          S.pushResult = { msg: parts.join('. ') + (sec > 5 ? ' (' + sec + ' ثانية)' : ''), kind: r.failed || r.stopped ? 'warn' : 'ok' };
          if (r.stopped === 'auth') return authLost('الدخول اتلغى أو خلص. ادخل تاني وكمّل الرفع (الأصناف محفوظة).');
          render();
        });
      });
    }).catch(function (e) { S.push = null; S.pushResult = { msg: errMsg(e), kind: 'err' }; render(); });
  }
  function drawPushProgress() {
    var box = document.getElementById('pushprog');
    if (!box || !S.push) return;
    var p = S.push;
    box.querySelector('i').style.width = (p.total ? Math.round(p.done / p.total * 100) : 0) + '%';
    box.querySelector('.lbl').textContent = 'جاري الرفع… ' + p.done + ' من ' + p.total + (p.failed ? ' (' + p.failed + ' فيهم خطأ)' : '');
  }
  function pushCard() {
    if (!S.push) return null;
    return h('div', { cls: 'card', id: 'pushprog' }, [h('div', { cls: 'lbl muted small', text: '' }), h('div', { cls: 'progress' }, h('i')),
      h('p', { cls: 'muted small', text: 'سيب الأداة مفتوحة لحد ما الرفع يخلص. لو النت قطع، دوس «رفع» تاني بعدين والأداة هتكمّل.' }),
      btn(S.push.cancel ? 'بيقف بعد الطلب الحالي…' : 'إيقاف الرفع', function (e) { if (S.push) { S.push.cancel = true; e.currentTarget.disabled = true; } }, 'block ghost small')]);
  }
  /** تحديث حالة الأصناف المرفوعة من السيستم (اتضافت؟ اترفضت؟). */
  function refreshStatus() {
    return myItems().then(function (list) {
      var ask = list.filter(function (x) { var k = syncStatus(x.it); return k === 'PENDING' || k === 'REJECTED'; });
      if (!ask.length) return { ok: true, changed: 0 };
      return api('intakeMine', { uuids: ask.map(function (x) { return x.it.id; }) }).then(function (r) {
        if (!r.ok) return r;
        var by = {}; (r.data.items || []).forEach(function (x) { by[x.uuid] = x; });
        var changed = 0;
        return Promise.all(ask.map(function (x) {
          var srv = by[x.it.id], it = x.it;
          if (!srv || (srv.status === it.sync.status && (srv.reason || '') === (it.sync.error || ''))) return null;
          if (srv.status !== 'PENDING' && srv.status !== 'APPROVED' && srv.status !== 'REJECTED') return null;
          changed++;
          it.sync.status = srv.status; it.sync.error = srv.status === 'REJECTED' ? srv.reason : '';
          it.sync.sku = srv.sku || ''; it.sync.barcode = srv.barcode || ''; it.sync.at = Date.now();
          return D.put('items', it);
        })).then(function () { return { ok: true, changed: changed }; });
      });
    });
  }

  SCREENS.queue = function (p) {
    if (p.start && !S.push) { p.start = false; startPush(p.countId); return; }
    return myItems().then(function (list) {
      var G = { new: [], PENDING: [], APPROVED: [], REJECTED: [] };
      list.forEach(function (x) { var k = syncStatus(x.it); if (k === 'error') k = 'new'; if (G[k]) G[k].push(x); });
      var toPush = G.new.length;
      var row = function (x) {
        var it = x.it, s = it.sync || {};
        var sub = x.count.storeName + ' · ' + fmtDate(it.updatedAt || it.createdAt);
        if (s.status === 'APPROVED' && s.sku) sub = 'الكود ' + s.sku + ' · ' + sub;
        return h('button', { cls: 'li', type: 'button', onclick: function () { if (syncStatus(it) === 'APPROVED') return viewItem(it); openItem(it.countId, it.id); } }, [
          h('div', { cls: 'grow' }, [h('div', { cls: 't', text: it.name }), h('div', { cls: 's', text: sub }),
            s.error && (s.status === 'error' || s.status === 'REJECTED') ? h('div', { cls: 's', style: 'color:var(--danger)', text: (s.status === 'REJECTED' ? 'سبب الرفض: ' : '') + s.error }) : null]),
          syncBadge(it)]);
      };
      var section = function (title, arr, hint) {
        if (!arr.length) return null;
        return h('div', { cls: 'stack' }, [h('h3', { text: title + ' (' + arr.length + ')' }), hint ? h('div', { cls: 'muted small', text: hint }) : null,
          h('div', { cls: 'list' }, arr.slice().reverse().slice(0, 300).map(row))]);
      };
      var stBtn = btn('تحديث الحالة من السيستم', function () {
        stBtn.disabled = true;
        refreshStatus().then(function (r) {
          if (!r) return;
          if (!r.ok) { stBtn.disabled = false; return toast(r.net ? 'مفيش نت' : r.error); }
          toast(r.changed ? 'اتحدّث ' + r.changed + ' صنف' : 'مفيش جديد'); render();
        });
      }, 'block ghost');
      $app.appendChild(bar('الرفع للسيستم', S.lists.review ? 'الأصناف بتستنى مراجعة المدير' : 'الأصناف بتتضاف على طول'));
      $app.appendChild(page([
        S.pushResult ? alertBox(S.pushResult.kind, S.pushResult.msg) : null,
        pushCard(),
        !list.length ? h('div', { cls: 'card empty-state', text: 'مفيش أصناف لسه.' }) : null,
        section('لسه ماترفعتش', G.new, toPush ? 'دوس «رفع» لما يكون فيه نت. الرفع مش بيحصل لوحده.' : ''),
        section('مرفوضة', G.REJECTED, 'افتح الصنف، صلّح اللي المدير قاله، واحفظ، وبعدين ارفع تاني.'),
        section('مستنية المراجعة', G.PENDING, 'تقدر لسه تعدّلها: التعديل بيتبعت لما ترفع تاني.'),
        section('اتضافت للسيستم', G.APPROVED),
        (G.PENDING.length || G.REJECTED.length) && !S.push ? stBtn : null
      ]));
      drawPushProgress();
      if (toPush && canSubmit() && !S.push) $app.appendChild(h('div', { cls: 'actions' }, [btn('رفع (' + toPush + ')', function () { startPush(); }, '', 'share')]));
    });
  };

  /* ===================== المراجعة (المدير) ===================== */

  var REVIEW_TABS = [['PENDING', 'مستنية'], ['REJECTED', 'مرفوضة'], ['APPROVED', 'اتضافت']];
  SCREENS.review = function (p) {
    if (!isApprover()) return home();
    var status = p.status || 'PENDING', offset = p.offset || 0, LIMIT = 100;
    $app.appendChild(bar('مراجعة الأصناف', 'الأصناف اللي اترفعت من أداة الجرد'));
    var body = h('main', { cls: 'page stack' }, h('div', { cls: 'muted', text: 'جاري التحميل من السيستم…' }));
    $app.appendChild(body);
    if (S.approving) { clear(body); body.appendChild(approveCard()); return; }
    return api('intakeReviewList', { status: status, limit: LIMIT, offset: offset }).then(function (r) {
      clear(body);
      if (!r.ok) { if (!r.auth) body.appendChild(alertBox('err', r.net ? 'المراجعة محتاجة نت.' : r.error)); return; }
      var d = r.data, sel = {};
      var tabs = h('div', { cls: 'seg', role: 'tablist' }, REVIEW_TABS.map(function (t) {
        return h('button', { type: 'button', cls: t[0] === status ? 'on' : '', text: t[1] + ' (' + (d.counts[t[0]] || 0) + ')', onclick: function () { go('review', { status: t[0] }, true); } });
      }));
      body.appendChild(tabs);
      if (S.reviewResult) { body.appendChild(alertBox(S.reviewResult.kind, S.reviewResult.msg, S.reviewResult.list)); S.reviewResult = null; }
      if (!d.rows.length) { body.appendChild(h('div', { cls: 'card empty-state', text: 'مفيش أصناف هنا.' })); return; }
      var pend = status === 'PENDING';
      var selCount = h('span', { cls: 'muted small' });
      var updSel = function () { var n = Object.keys(sel).length; selCount.textContent = n ? 'متحدد ' + n : ''; apBtn.disabled = rjBtn.disabled = !n; };
      var list = h('div', { cls: 'list' });
      d.rows.forEach(function (x) {
        var f = x.fields || {};
        var sub = [x.store, 'بيع ' + (f['سعر القطاعي'] || '—'), 'تكلفة ' + (f['سعر التكلفة'] || '—'), 'كمية ' + fmtNum(x.qty), x.by].filter(Boolean).join(' · ');
        var cb = pend ? h('input', { type: 'checkbox', 'aria-label': 'اختيار ' + x.name }) : null;
        if (cb) cb.addEventListener('change', function () { if (cb.checked) sel[x.intake_id] = 1; else delete sel[x.intake_id]; updSel(); });
        var img = x.photos && x.photos[0] ? h('img', { cls: 'thumb', src: x.photos[0], alt: '', loading: 'lazy', referrerpolicy: 'no-referrer' }) : h('div', { cls: 'thumb empty' }, icon('image'));
        if (img.tagName === 'IMG') img.addEventListener('error', function () { img.style.visibility = 'hidden'; });
        list.appendChild(h('div', { cls: 'li' }, [cb, img,
          h('button', { cls: 'grow linkrow', type: 'button', style: 'text-align:start;background:none;border:0;padding:0;color:inherit;font:inherit', onclick: function () { reviewItem(x, status); } }, [
            h('div', { cls: 't', text: x.name + (x.variants ? ' (' + x.variants + ' لون/مقاس)' : '') }), h('div', { cls: 's', text: sub }),
            x.reason ? h('div', { cls: 's', style: 'color:' + (status === 'REJECTED' ? 'var(--danger)' : 'inherit'), text: x.reason }) : null,
            x.sku ? h('div', { cls: 's ltr', text: x.sku + (x.barcode ? ' · ' + x.barcode : '') }) : null])]));
      });
      if (pend) {
        body.appendChild(h('div', { cls: 'row', style: 'justify-content:space-between' }, [
          h('button', { cls: 'linkbtn', type: 'button', text: 'اختيار الكل في الصفحة', onclick: function () {
            [].forEach.call(list.querySelectorAll('input[type=checkbox]'), function (c) { c.checked = true; });
            d.rows.forEach(function (x) { sel[x.intake_id] = 1; }); updSel(); } }), selCount]));
      }
      body.appendChild(list);
      if (d.total > LIMIT) body.appendChild(h('div', { cls: 'row', style: 'justify-content:space-between' }, [
        offset > 0 ? btn('السابق', function () { go('review', { status: status, offset: Math.max(0, offset - LIMIT) }, true); }, 'ghost small') : h('span'),
        h('span', { cls: 'muted small', text: (offset + 1) + '–' + Math.min(offset + LIMIT, d.total) + ' من ' + d.total }),
        offset + LIMIT < d.total ? btn('التالي', function () { go('review', { status: status, offset: offset + LIMIT }, true); }, 'ghost small') : h('span')]));
      var apBtn = btn('اعتماد المتحدد', function () { approveIds(Object.keys(sel), d.rows); }, '', 'check');
      var rjBtn = btn('رفض المتحدد', function () { rejectIds(Object.keys(sel)); }, 'ghost');
      if (pend) { $app.appendChild(h('div', { cls: 'actions' }, [apBtn, rjBtn])); updSel(); }
    });
  };
  function reviewItem(x, status) {
    var f = x.fields || {}, dl = [];
    Object.keys(f).forEach(function (k) { dl.push(h('dt', { text: k }), h('dd', { text: String(f[k]) })); });
    dl.push(h('dt', { text: 'اللي رفعه' }), h('dd', { text: x.by + (x.device ? ' · ' + x.device : '') }), h('dt', { text: 'اترفع' }), h('dd', { text: fmtDate(x.created_at) }));
    if (x.variants) dl.push(h('dt', { text: 'ألوان/مقاسات' }), h('dd', { text: x.variants + ' (إجمالي الكمية ' + fmtNum(x.qty) + ')' }));
    var pics = h('div', { cls: 'thumbs' }, (x.photos || []).map(function (u) { var im = h('img', { src: u, alt: '', loading: 'lazy', referrerpolicy: 'no-referrer', style: 'width:96px;height:96px;object-fit:cover;border-radius:10px' }); im.addEventListener('error', function () { im.remove(); }); return im; }));
    var acts = status === 'PENDING' ? [{ text: 'اعتماد', value: 'ok' }, { text: 'رفض', value: 'no', cls: 'ghost' }, { text: 'رجوع', value: null, cls: 'ghost' }] : [{ text: 'رجوع', value: null, cls: 'ghost' }];
    sheet(x.name, [pics, h('dl', { cls: 'kv' }, dl), x.reason ? alertBox(status === 'REJECTED' ? 'err' : 'info', x.reason) : null], acts).then(function (a) {
      if (a === 'ok') approveIds([x.intake_id], [x]);
      if (a === 'no') rejectIds([x.intake_id]);
    });
  }
  function approveCard() {
    var A = S.approving;
    return h('div', { cls: 'card', id: 'approveprog' }, [h('h2', { text: 'جاري الاعتماد' }),
      h('div', { cls: 'lbl muted small', text: A.done + ' من ' + A.total }), h('div', { cls: 'progress' }, h('i', { style: 'width:' + Math.round(A.done / A.total * 100) + '%' })),
      h('p', { cls: 'muted small', text: 'سيب الشاشة دي مفتوحة. جوجل بيسمح بعدد معيّن من العمليات في الدقيقة، فالسيستم بيمشي على مهله (حوالي ' + Math.max(1, Math.ceil(A.total * 3.75 / 60)) + ' دقيقة للكل).' }),
      btn(A.cancel ? 'بيقف بعد الدفعة الحالية…' : 'إيقاف', function (e) { A.cancel = true; e.currentTarget.disabled = true; }, 'block ghost small')]);
  }
  function approveIds(ids, rows) {
    if (!ids.length || S.approving) return;
    var mins = Math.max(1, Math.ceil(ids.length * 3.75 / 60));
    confirmBox('اعتماد ' + ids.length + ' صنف؟', 'السيستم هيعمل لكل صنف كود وباركود، ويضيفه برصيده الافتتاحي وصوره وكود المورد. ده بياخد حوالي ' + mins + ' دقيقة' + (ids.length > 40 ? '، والأحسن تعمله بعيد عن وقت الزحمة في الكاشير' : '') + '.', 'اعتماد').then(function (ok) {
      if (!ok) return;
      S.approving = { done: 0, total: ids.length, cancel: false };
      render();
      SY.approve({ url: S.apiUrl, token: S.auth.token, ids: ids, chunk: 60,
        isCancelled: function () { return S.approving && S.approving.cancel; },
        onProgress: function (p) {
          if (!S.approving) return; S.approving.done = p.done;
          var c = document.getElementById('approveprog');
          if (c) { c.querySelector('.lbl').textContent = p.done + ' من ' + p.total; c.querySelector('i').style.width = Math.round(p.done / p.total * 100) + '%'; }
        }
      }).then(function (r) {
        S.approving = null;
        var list = r.failed.map(function (f) { return (f.item_name || f.intake_id) + ': ' + f.error; });
        var msg = 'اتعتمد ' + r.approved.length + ' صنف.';
        if (r.failed.length) msg += ' ' + r.failed.length + ' صنف ماتعتمدوش:';
        if (r.stopped === 'net') msg += ' النت قطع: الباقي (' + (r.left || 0) + ') لسه مستني.';
        if (r.stopped === 'cancel') msg += ' وقفت: الباقي (' + (r.left || 0) + ') لسه مستني.';
        if (r.stopped === 'error' || r.stopped === 'denied') msg += ' ' + r.error;
        S.reviewResult = { kind: r.failed.length || r.stopped ? 'warn' : 'ok', msg: msg, list: list };
        if (r.stopped === 'auth') return authLost(r.error);
        render();
      });
    });
  }
  function rejectIds(ids) {
    if (!ids.length) return;
    var t = h('textarea', { rows: 3, maxlength: 300, placeholder: 'مثال: السعر غلط، الصورة مش واضحة' });
    sheet('رفض ' + ids.length + ' صنف', [field('السبب (الموظف هيشوفه)', t)], [
      { text: 'رفض', value: true, cls: 'danger', check: function () { if (!C.str(t.value)) { toast('اكتب السبب'); return false; } return true; } }, { text: 'رجوع', cls: 'ghost', value: false }]).then(function (ok) {
      if (!ok) return;
      api('intakeReject', { ids: ids, reason: C.str(t.value) }).then(function (r) {
        if (!r.ok) { if (!r.auth) toast(r.net ? 'مفيش نت' : r.error); return; }
        S.reviewResult = { kind: 'ok', msg: 'اترفض ' + r.data.rejected + ' صنف. الموظف هيشوف السبب لما يحدّث الحالة.' };
        render();
      });
    });
  }

  /* ===================== المساعدة ===================== */

  SCREENS.help = function () {
    $app.appendChild(bar('طريقة الشغل', 'المساعدة'));
    $app.appendChild(page([
      h('div', { cls: 'card' }, [h('h2', { text: 'الجرد على الموبايل' }), h('ol', { cls: 'steps' }, [
        h('li', { text: 'ادخل باسم المستخدم وكلمة السر بتوعك في السيستم (أول دخول محتاج نت، وبعدها الأداة بتشتغل من غير نت لحد ' + ((S.auth && S.auth.expires_at) ? 'يوم ' + fmtDate(S.auth.expires_at) : 'المدة اللي المدير محددها') + ').' }),
        h('li', { text: 'اختار المخزن واضغط «بدء الجرد».' }),
        h('li', { text: 'اضغط «إضافة صنف». الكاميرا بتفتح لوحدها: كل ضغطة على الزرار الأبيض بتحفظ صورة.' }),
        h('li', { text: 'اكتب الاسم وسعر البيع والتكلفة والكمية وكود الصنف عند المورد، واختار التصنيف. باقي البيانات في «بيانات إضافية».' }),
        h('li', { text: '«حفظ وصنف جديد» بيحفظ ويفتح صنف جديد على طول، والتصنيف والمورد بيفضلوا زي ما هما.' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'الرفع للسيستم' }), h('ol', { cls: 'steps' }, [
        h('li', { text: 'لما يبقى فيه نت، دوس «رفع». الأداة مش بترفع لوحدها.' }),
        h('li', { text: 'الأصناف بتترفع مجموعات ورا بعض على مهلها، علشان جوجل بيسمح بعدد معيّن من العمليات في الدقيقة. لو النت قطع، دوس «رفع» تاني والأداة هتكمّل من مكان ما وقفت، ومن غير ما تكرر حاجة.' }),
        h('li', { text: 'لو السيستم لقى غلط في صنف، الصنف بيظهر في «لسه ماترفعتش» ومعاه السبب. افتحه وصلّحه وارفع تاني.' }),
        h('li', { text: 'الكود والباركود بيعملهم السيستم لما المدير يعتمد الصنف، وبتشوفهم من «الأصناف المرفوعة» ← «تحديث الحالة».' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'حاجات مهمة' }), h('ul', { cls: 'steps' }, [
        h('li', { text: 'الأداة للأصناف الجديدة: الصنف اللي اسمه موجود في السيستم مش بيترفع.' }),
        h('li', { text: 'أقصى 12 صورة للصنف كله.' }),
        h('li', { text: 'الأصناف محفوظة على الموبايل ده لحد ما تترفع. ماتمسحش بيانات المتصفح أو الأداة قبل الرفع.' }),
        h('li', { text: '«ملف احتياطي» جوه الجردة بيعمل ملف Excel والصور للأصناف اللي ماترفعتش، لو الربط المباشر وقف لأي سبب.' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'التثبيت على الموبايل' }), h('ul', { cls: 'steps' }, [
        h('li', { text: 'أندرويد (Chrome): من القايمة (⋮) اختار «تثبيت التطبيق» أو «إضافة إلى الشاشة الرئيسية».' }),
        h('li', { text: 'آيفون (Safari): زرار المشاركة ← «إضافة إلى الشاشة الرئيسية». على الآيفون الصور بتتحفظ JPG، والسيستم بيقبلها عادي.' })])]),
      h('p', { cls: 'center muted small', text: 'النسخة ' + APP_VERSION })
    ]));
  };

  /* ===================== إعدادات الجهاز (اللي عنده صلاحية المراجعة) ===================== */

  function needAdmin() { if (!isApprover()) { home(); return false; } return true; }
  SCREENS.admin = function () {
    if (!needAdmin()) return;
    return D.all('counts').then(function (counts) {
      var row = function (title, sub, fn) {
        return h('button', { cls: 'li', type: 'button', onclick: fn }, [h('div', { cls: 'grow' }, [h('div', { cls: 't', text: title }), h('div', { cls: 's', text: sub })])]);
      };
      $app.appendChild(bar('إعدادات الجهاز', S.user.name));
      $app.appendChild(page([
        h('div', { cls: 'list' }, [
          row('رابط السيستم وكود الجهاز', S.apiUrl ? S.apiUrl.replace(/^https:\/\//, '').slice(0, 48) + '…' : 'مش متحدد', function () { go('setup'); }),
          row('الجردات على الجهاز', counts.length + ' جردة (كل المستخدمين)', function () { go('adminCounts'); }),
          row('الجهاز والباركود', 'كود الجهاز ' + S.deviceCode + ' · للملف الاحتياطي', function () { go('adminDevice'); })
        ]),
        h('p', { cls: 'muted small', text: 'المستخدمين وكلمات السر والصلاحيات بقت من السيستم نفسه. المخازن والتصنيفات والموردين بتيجي من السيستم بـ «تحديث القوائم».' })
      ]));
    });
  };

  SCREENS.adminCounts = function () {
    if (!needAdmin()) return;
    return D.all('counts').then(function (list) {
      list.sort(function (a, b) { return (b.startedAt || 0) - (a.startedAt || 0); });
      var box = h('div', { cls: 'list' });
      list.forEach(function (c) {
        var s = h('div', { cls: 's', text: (c.userName || '') + ' · ' + fmtDate(c.startedAt) });
        box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { adminCountMenu(c); } }, [
          h('div', { cls: 'grow' }, [h('div', { cls: 't', text: c.storeName }), s]),
          c.status === 'done' ? h('span', { cls: 'badge ok', text: 'اتصدّرت' }) : h('span', { cls: 'badge acc', text: 'مفتوحة' })]));
        countItems(c.id).then(function (items) { s.textContent = (c.userName || '') + ' · ' + fmtDate(c.startedAt) + ' · ' + items.length + ' صنف'; });
      });
      $app.appendChild(bar('الجردات على الجهاز', 'إعدادات الأداة'));
      $app.appendChild(page([list.length ? box : h('div', { cls: 'card empty-state', text: 'مفيش جردات.' }),
        h('p', { cls: 'muted small', text: 'امسح الجردات اللي اترفعت على السيستم علشان توفّر مساحة على الموبايل.' })]));
    });
  };
  function adminCountMenu(c) {
    var acts = [];
    if (c.status === 'done') acts.push({ text: 'الملف (مشاركة / تنزيل)', value: 'file' });
    acts.push({ text: 'مسح الجردة', value: 'del', cls: 'danger' }, { text: 'رجوع', value: null, cls: 'ghost' });
    sheet(c.storeName + ' · ' + (c.userName || ''), h('div', { cls: 'muted small', text: c.status === 'done' ? 'اتصدّرت ' + fmtDate(c.finishedAt) : 'لسه مفتوحة' }), acts).then(function (a) {
      if (a === 'file') go('done', { id: c.id });
      if (a === 'del') confirmBox('مسح الجردة؟', c.status === 'done' ? 'اتأكد إن الملف اترفع على السيستم الأول.' : 'الجردة دي لسه مفتوحة وماتصدّرتش! أصنافها وصورها هيتمسحوا.', 'مسح نهائي', true).then(function (ok) {
        if (ok) D.deleteCount(c.id).then(function () { S.pkg = null; toast('اتمسحت'); go('adminCounts', {}, true); });
      });
    });
  }

  SCREENS.adminDevice = function () {
    if (!needAdmin()) return;
    return Promise.all([D.peekCounter(), D.estimate(), navigator.storage && navigator.storage.persisted ? navigator.storage.persisted() : Promise.resolve(null)]).then(function (r) {
      var next = r[0], est = r[1], persisted = r[2];
      var sample = ''; try { sample = C.makeBarcode(S.deviceCode, next); } catch (e) { sample = errMsg(e); }
      $app.appendChild(bar('الجهاز والباركود', 'إعدادات الأداة'));
      $app.appendChild(page([
        h('div', { cls: 'card' }, [h('dl', { cls: 'kv' }, [
          h('dt', { text: 'كود الجهاز' }), h('dd', { cls: 'ltr', text: S.deviceCode }),
          h('dt', { text: 'الرقم الجاي في العداد' }), h('dd', { cls: 'ltr num', text: String(next) }),
          h('dt', { text: 'الباركود الجاي' }), h('dd', { cls: 'ltr num', text: sample }),
          h('dt', { text: 'المساحة المستخدمة' }), h('dd', { text: est && est.usage ? fmtSize(est.usage) + (est.quota ? ' من ' + fmtSize(est.quota) : '') : '—' }),
          h('dt', { text: 'حماية البيانات من المسح' }), h('dd', { text: persisted === null ? 'غير معروف' : persisted ? 'مفعّلة' : 'مش مفعّلة (المتصفح ممكن يمسح البيانات لو المساحة قلّت)' }),
          h('dt', { text: 'النسخة' }), h('dd', { text: APP_VERSION })])]),
        h('div', { cls: 'card' }, [h('h3', { text: 'شكل الباركود' }), h('p', { cls: 'muted small', style: 'margin:0', text: 'EAN-13: ' + C.BARCODE_PREFIX + ' + كود الجهاز (رقمين) + عداد 8 أرقام + رقم التحقق. العداد مابيرجعش لورا ومابيكررش رقم حتى لو صنف اتمسح. السيستم بيرفض الباركود اللي بيبدأ بـ 2 لأنه محجوز لباركوداته هو، علشان كده البداية ' + C.BARCODE_PREFIX + '.' })]),
        btn('تغيير كود الجهاز', changeDevice, 'block ghost'),
        btn('رفع رقم العداد', raiseCounter, 'block ghost'),
        persisted === false ? btn('طلب حماية البيانات من المسح', function () { D.persist().then(function (ok) { toast(ok ? 'اتفعّلت' : 'المتصفح مارضيش. ثبّت الأداة على الشاشة الرئيسية وجرّب تاني'); go('adminDevice', {}, true); }); }, 'block ghost') : null
      ]));
    });
  };
  function changeDevice() {
    var dc = input(S.deviceCode, { mode: 'numeric', max: 2, dir: 'ltr' });
    sheet('تغيير كود الجهاز', [h('p', { cls: 'muted small', text: 'غيّره بس لو موبايلين بقوا بنفس الكود، أو لو الأداة اتمسحت واتثبتت من جديد. الكود الجديد لازم يكون مااستخدمش على أي موبايل قبل كده.' }), field('كود الجهاز', dc)],
      [{ text: 'حفظ', value: true, check: function () { if (!C.validDeviceCode(C.digits(dc.value))) { toast('رقمين بالظبط'); return false; } return true; } }, { text: 'رجوع', cls: 'ghost', value: false }]).then(function (ok) {
      if (!ok) return;
      var code = C.digits(dc.value);
      D.kvSet('deviceCode', code).then(function () { S.deviceCode = code; toast('اتغير كود الجهاز'); go('adminDevice', {}, true); });
    });
  }
  function raiseCounter() {
    var n = input('', { mode: 'numeric', dir: 'ltr' });
    sheet('رفع رقم العداد', [h('p', { cls: 'muted small', text: 'استخدمه لو الأداة اتثبتت من جديد بنفس كود الجهاز: اكتب رقم أكبر من آخر رقم اتستخدم. العداد بيتقدّم بس، مابيرجعش.' }), field('الرقم الجديد', n)],
      [{ text: 'حفظ', value: true }, { text: 'رجوع', cls: 'ghost', value: false }]).then(function (ok) {
      if (!ok) return;
      var v = Number(C.digits(n.value));
      if (!(v > 0) || v > C.COUNTER_MAX) return toast('رقم غير صحيح');
      D.raiseCounter(v).then(function () { toast('اتحدّث العداد'); go('adminDevice', {}, true); }).catch(function (e) { toast(errMsg(e)); });
    });
  }

  /* ===================== التشغيل ===================== */

  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); S.installEvt = e; });
  function registerSW() {
    if (!('serviceWorker' in navigator)) return;
    var reloading = false;
    navigator.serviceWorker.addEventListener('controllerchange', function () { if (reloading) return; reloading = true; location.reload(); });
    navigator.serviceWorker.register('sw.js').then(function (reg) {
      var watch = function (w) { if (!w) return; w.addEventListener('statechange', function () { if (w.state === 'installed' && navigator.serviceWorker.controller) { S.swWaiting = w; if (!document.querySelector('.update')) $app.insertBefore(updateBar(), $app.firstChild); } }); };
      if (reg.waiting && navigator.serviceWorker.controller) { S.swWaiting = reg.waiting; }
      watch(reg.installing);
      reg.addEventListener('updatefound', function () { watch(reg.installing); });
    }).catch(function () {});
  }

  function boot() {
    if (!window.indexedDB) { $app.innerHTML = ''; $app.appendChild(h('div', { cls: 'boot', text: 'المتصفح ده مايدعمش التخزين على الجهاز. استخدم Chrome أو Safari حديث.' })); return; }
    registerSW();
    D.open().then(function () {
      return Promise.all([D.kvGet('deviceCode', ''), D.kvGet('apiUrl', ''), D.kvGet('auth'), loadLists(), D.all('kv')]);
    }).then(function (r) {
      S.deviceCode = r[0] || '';
      S.apiUrl = C.str(r[1]) || CONFIG_URL;
      var drafts = r[4].filter(function (x) { return /^draft:/.test(x.k) && x.v && x.v.draftKey; }).map(function (x) { return x.v.draftKey; });
      D.cleanupDrafts(drafts).catch(function () {});
      if (!S.deviceCode || !SY.isUrl(S.apiUrl)) return root('setup');
      var a = r[2];
      if (tokenValid(a)) { S.auth = a; S.user = { id: a.profile.user_id, name: a.profile.full_name }; return root('home'); }
      if (a) D.kvDel('auth');
      root('login');
    }).catch(function (e) { clear($app); $app.appendChild(h('div', { cls: 'page' }, alertBox('err', errMsg(e)))); });
  }
  boot();
})();
