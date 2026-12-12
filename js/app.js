/* أداة الجرد — الواجهة
 * الشاشات: أول تشغيل ← الدخول ← اختيار المخزن ← الجردة (لستة الأصناف) ← إضافة صنف بالكاميرا ← إنهاء الجرد (ملف واحد).
 */
(function () {
  'use strict';
  var C = window.WTCore, X = window.WTXlsx, D = window.WTDB, CAM = window.WTCamera;
  var APP_VERSION = '1.0.0';
  var SESSION_HOURS = 12;
  var $app = document.getElementById('app');
  var S = { user: null, admin: false, lists: { stores: [], categories: [], suppliers: [] }, deviceCode: '', stack: [], leave: null,
    installEvt: null, sticky: {}, pkg: null, video: null, swWaiting: null };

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

  /* ===================== كلمات المرور ===================== */

  function b64(buf) { var s = '', b = new Uint8Array(buf); for (var i = 0; i < b.length; i++) s += String.fromCharCode(b[i]); return btoa(s); }
  function unb64(s) { var bin = atob(s), b = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i); return b; }
  function newSalt() { var b = new Uint8Array(16); crypto.getRandomValues(b); return b64(b); }
  function hashPw(pw, salt) {
    if (!crypto.subtle) return Promise.reject(new Error('الأداة لازم تتفتح من رابط https (زي GitHub Pages)'));
    return crypto.subtle.importKey('raw', new TextEncoder().encode(String(pw)), 'PBKDF2', false, ['deriveBits']).then(function (k) {
      return crypto.subtle.deriveBits({ name: 'PBKDF2', salt: unb64(salt), iterations: 120000, hash: 'SHA-256' }, k, 256);
    }).then(b64);
  }
  function checkPw(pw, salt, hash) { return hashPw(pw, salt).then(function (x) { return x === hash; }); }

  /* ===================== البيانات ===================== */

  function loadLists() {
    return Promise.all(['stores', 'categories', 'suppliers'].map(function (t) { return D.get('lists', t); })).then(function (r) {
      S.lists = { stores: (r[0] && r[0].names) || [], categories: (r[1] && r[1].names) || [], suppliers: (r[2] && r[2].names) || [] };
    });
  }
  function users() { return D.all('users').then(function (l) { return l.sort(function (a, b) { return a.name.localeCompare(b.name, 'ar'); }); }); }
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
    var pw1 = input('', { type: 'password', ac: 'new-password' }), pw2 = input('', { type: 'password', ac: 'new-password' });
    var dc = input('', { mode: 'numeric', max: 2, ph: '01', dir: 'ltr' }), msg = h('div');
    var go1 = btn('حفظ وبدء الإعداد', function () {
      clear(msg);
      var e = [], code = C.digits(dc.value);
      if (pw1.value.length < 6) e.push('كلمة سر المدير 6 حروف أو أرقام على الأقل');
      if (pw1.value !== pw2.value) e.push('كلمتين السر مش زي بعض');
      if (!C.validDeviceCode(code)) e.push('كود الجهاز رقمين بالظبط (مثال: 01)');
      if (e.length) return msg.appendChild(alertBox('err', '', e));
      go1.disabled = true;
      var salt = newSalt();
      hashPw(pw1.value, salt).then(function (hash) {
        return Promise.all([D.kvSet('admin', { salt: salt, hash: hash }), D.kvSet('deviceCode', code), D.kvSet('setupAt', Date.now())]);
      }).then(function () { S.deviceCode = code; S.admin = true; D.persist(); toast('تم حفظ الإعداد'); root('admin'); })
        .catch(function (err) { go1.disabled = false; msg.appendChild(alertBox('err', errMsg(err))); });
    }, 'block');
    $app.appendChild(bar('أداة الجرد', 'أول تشغيل على الجهاز ده', { back: false }));
    $app.appendChild(page([
      h('div', { cls: 'card' }, [h('h2', { text: 'إعداد الجهاز' }),
        h('p', { cls: 'muted', text: 'الخطوة دي بتتعمل مرة واحدة. بعدها هتضيف المستخدمين والمخازن والتصنيفات والموردين من الإعدادات.' }),
        field('كلمة سر المدير', pw1, { req: true, hint: 'دي اللي بتفتح الإعدادات. احفظها في مكان أمين.' }),
        field('تأكيد كلمة السر', pw2, { req: true }),
        field('كود الجهاز', dc, { req: true, hint: 'رقمين، مختلفين لكل موبايل بيجرد (01، 02، 03…). الكود ده جزء من الباركود اللي الأداة بتعمله. لو الموبايل ده اتمسحت بيانات الأداة عليه قبل كده، اختار كود جديد ماتستخدمش قبل كده.' }),
        msg, h('div', { style: 'margin-top:14px' }, go1)])
    ]));
  };

  /* ===================== الدخول ===================== */

  SCREENS.login = function () {
    return users().then(function (list) {
      list = list.filter(function (u) { return u.active !== false && u.hash; });
      var sel = select(list.map(function (u) { return u.name; }), '', null, '— اختار اسمك —');
      var pw = input('', { type: 'password', ac: 'current-password', enter: 'go' }), msg = h('div');
      var doLogin = function () {
        clear(msg);
        var u = list.filter(function (x) { return x.name === sel.value; })[0];
        if (!u) return msg.appendChild(alertBox('err', 'اختار اسمك من القايمة'));
        if (!pw.value) return msg.appendChild(alertBox('err', 'اكتب كلمة السر'));
        loginBtn.disabled = true;
        checkPw(pw.value, u.salt, u.hash).then(function (ok) {
          loginBtn.disabled = false;
          if (!ok) { pw.value = ''; return msg.appendChild(alertBox('err', 'كلمة السر غلط')); }
          S.user = { id: u.id, name: u.name };
          D.kvSet('session', { userId: u.id, at: Date.now() });
          D.persist();
          root('home');
        }).catch(function (e) { loginBtn.disabled = false; msg.appendChild(alertBox('err', errMsg(e))); });
      };
      pw.addEventListener('keydown', function (e) { if (e.key === 'Enter') doLogin(); });
      var loginBtn = btn('دخول', doLogin, 'block');
      $app.appendChild(bar('أداة الجرد', 'تسجيل الدخول', { back: false, right: [h('button', { type: 'button', 'aria-label': 'المساعدة', onclick: function () { go('help'); } }, icon('help'))] }));
      $app.appendChild(page([
        list.length ? null : alertBox('warn', 'مفيش مستخدمين لسه. افتح «إعدادات الأداة» وضيف المستخدمين وكلمات السر بتاعتهم.'),
        h('div', { cls: 'card' }, [field('الاسم', sel), field('كلمة السر', pw), msg, h('div', { style: 'margin-top:14px' }, loginBtn)]),
        installCard(),
        h('div', { cls: 'center' }, [h('button', { cls: 'linkbtn', type: 'button', text: 'إعدادات الأداة (المدير)', onclick: adminLogin })]),
        h('p', { cls: 'center muted small', text: 'النسخة ' + APP_VERSION + ' · كود الجهاز ' + (S.deviceCode || '—') })
      ]));
    });
  };
  function installCard() {
    if (!S.installEvt) return null;
    return h('div', { cls: 'card row' }, [h('div', { cls: 'grow' }, [h('h3', { text: 'تثبيت الأداة على الموبايل' }), h('div', { cls: 'muted small', text: 'علشان تفتحها من الشاشة الرئيسية وتشتغل من غير نت.' })]),
      btn('تثبيت', function () { var ev = S.installEvt; S.installEvt = null; ev.prompt(); ev.userChoice.then(function () { render(); }); }, 'small ghost')]);
  }
  function adminLogin() {
    var pw = input('', { type: 'password', ac: 'current-password' }), msg = h('div');
    var ok = false;
    sheet('إعدادات الأداة', [field('كلمة سر المدير', pw), msg], [
      { text: 'فتح الإعدادات', value: true, check: function () { return ok; } }, { text: 'رجوع', cls: 'ghost', value: false }]);
    // الفحص async: بنعمله على Enter أو على زرار الفتح
    var b = document.querySelector('.sheet .btns .btn');
    var run = function () {
      clear(msg);
      D.kvGet('admin').then(function (a) { return a ? checkPw(pw.value, a.salt, a.hash) : false; }).then(function (good) {
        if (!good) { msg.appendChild(alertBox('err', 'كلمة السر غلط')); return; }
        ok = true; S.admin = true; b.click(); go('admin');
      });
    };
    b.addEventListener('click', function () { if (!ok) run(); });
    pw.addEventListener('keydown', function (e) { if (e.key === 'Enter') run(); });
  }

  /* ===================== الرئيسية ===================== */

  SCREENS.home = function () {
    return Promise.all([D.all('counts'), loadLists()]).then(function (r) {
      var mine = r[0].filter(function (c) { return c.userId === S.user.id; }).sort(function (a, b) { return (b.startedAt || 0) - (a.startedAt || 0); });
      var open = mine.filter(function (c) { return c.status !== 'done'; }), done = mine.filter(function (c) { return c.status === 'done'; }).slice(0, 30);
      var store = select(S.lists.stores, S.lists.stores.length === 1 ? S.lists.stores[0] : '', null, '— اختار المخزن —');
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
      $app.appendChild(page([
        h('div', { cls: 'card' }, [h('h2', { text: 'جردة جديدة' }),
          S.lists.stores.length ? field('المخزن', store, { hint: 'كل الأصناف اللي هتسجلها هتتسجل على المخزن ده.' }) : alertBox('warn', 'مفيش مخازن في الأداة. اطلب من المدير يضيفها من الإعدادات.'),
          msg, S.lists.stores.length ? h('div', { style: 'margin-top:12px' }, start) : null]),
        open.length ? h('h3', { text: 'جردات مفتوحة' }) : null,
        open.length ? countList(open) : null,
        done.length ? h('h3', { text: 'جردات منتهية' }) : null,
        done.length ? countList(done) : null,
        installCard()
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
      countItems(c.id).then(function (items) { info.textContent = fmtDate(c.startedAt) + ' · ' + items.length + ' صنف' + (c.userName && S.admin ? ' · ' + c.userName : ''); });
    });
    return box;
  }
  function logout() { D.kvDel('session'); S.user = null; root('login'); }

  /* ===================== الجردة ===================== */

  SCREENS.count = function (p) {
    return Promise.all([D.get('counts', p.id), countItems(p.id), D.kvGet('draft:' + p.id)]).then(function (r) {
      var count = r[0], items = r[1], draft = r[2];
      if (!count) throw new Error('الجردة دي مش موجودة');
      var done = count.status === 'done';
      var photos = 0, qty = 0;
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
          box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { if (done) return viewItem(it); openItem(count.id, it.id); } }, [th,
            h('div', { cls: 'grow' }, [h('div', { cls: 't', text: it.name }), h('div', { cls: 's', text: q2 + ' · البيع ' + (fmtNum(it.retail) || '—') + ' · ' + (it.photoIds || []).length + ' صورة' })]),
            errs.length ? h('span', { cls: 'badge err', text: 'ناقص' }) : null]));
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
        h('div', { cls: 'stats' }, [stat(items.length, 'صنف'), stat(photos, 'صورة'), stat(fmtNum(qty) || '0', 'إجمالي الكمية')]),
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
        act.appendChild(btn('إنهاء الجرد', function () { go('finish', { id: count.id }); }, 'ghost', 'check'));
      }
      $app.appendChild(act);
    });
  };
  function stat(v, l) { return h('div', { cls: 'stat' }, [h('b', { cls: 'num', text: String(v) }), h('span', { text: l })]); }
  /** فتح صنف. لو فيه صنف تاني لسه ما اتحفظش في نفس الجردة، نسأل الأول علشان صوره ماتضيعش. */
  function openItem(countId, itemId) {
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
    confirmBox('فتح الجردة للتعديل؟', 'لو كنت رفعت الملف على السيستم قبل كده، الأصناف اللي اترفعت هتتخطى لو رفعتها تاني (نفس الاسم)، لكن الصور هتتضاف تاني. ارفع بعد التعديل الأصناف الجديدة أو اللي ما اترفعتش بس.', 'فتح للتعديل').then(function (ok) {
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
      h('dt', { text: 'الصور' }), h('dd', { text: String((it.photoIds || []).length) }),
      h('dt', { text: 'الباركود' }), h('dd', { cls: 'ltr', text: rows.map(function (r) { return r.barcode; }).join('، ') })
    ])], [{ text: 'رجوع', cls: 'ghost', value: null }]);
  }

  /* ===================== إضافة / تعديل صنف ===================== */

  var FIELDS = ['name', 'retail', 'cost', 'qty', 'supplierCode', 'category', 'supplier', 'wholesale', 'unit', 'units', 'defSale', 'defPurchase', 'qtyUnit', 'minQty', 'description', 'sellWholesale', 'gallery'];

  // لقطة من حالة الصنف عشان نعرف اتغير ولا لأ (حقول، ألوان، ترتيب الصور، المحذوف)
  function snapItem(f, variants, photoIds, removed) {
    return JSON.stringify({
      f: FIELDS.map(function (k) { var v = f[k]; return v === undefined || v === null ? '' : String(v); }),
      v: (variants || []).map(function (x) { return [x.name || '', x.color || '', String(x.qty === undefined ? '' : x.qty), x.supplierCode || '']; }),
      p: photoIds || [], r: removed || []
    });
  }

  SCREENS.item = function (p) {
    var countId = p.countId, itemId = p.itemId || '';
    return Promise.all([D.get('counts', countId), itemId ? D.get('items', itemId) : null, D.kvGet('draft:' + countId), countItems(countId)]).then(function (r) {
      var count = r[0], item = r[1], draft = r[2], others = r[3].filter(function (x) { return x.id !== itemId; });
      if (!count || count.status === 'done') throw new Error('الجردة دي منتهية. افتحها للتعديل الأول');
      if (itemId && !item) throw new Error('الصنف ده مش موجود');
      var F = { id: itemId || C.uuid(), isNew: !itemId, f: {}, variants: [], photos: [], removed: [], draftKey: C.uuid(), restored: false };
      if (item) {
        FIELDS.forEach(function (k) { F.f[k] = item[k] === undefined ? '' : item[k]; });
        F.variants = (item.variants || []).map(function (v) { return { vid: v.vid, name: v.name, color: v.color, qty: v.qty, supplierCode: v.supplierCode, barcode: v.barcode }; });
      } else {
        FIELDS.forEach(function (k) { F.f[k] = ''; });
        var st = S.sticky[countId] || {};
        F.f.category = st.category || ''; F.f.supplier = st.supplier || '';
      }
      var use = draft && (draft.itemId || '') === itemId ? draft : null;
      var photoIds = item ? (item.photoIds || []).slice() : [];
      F.base = snapItem(F.f, F.variants, photoIds, []);
      if (use) {
        F.f = Object.assign(F.f, use.f || {}); F.variants = use.variants || F.variants; F.draftKey = use.draftKey; F.removed = use.removed || [];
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
        D.kvSet('draft:' + count.id, { itemId: F.isNew ? '' : F.id, draftKey: F.draftKey, f: F.f, variants: F.variants,
          photoIds: F.photos.map(function (x) { return x.id; }), removed: F.removed, at: Date.now() });
      }, 300);
    };
    var dirty = function () { return F.restored || snapItem(F.f, F.variants, F.photos.map(function (x) { return x.id; }), F.removed) !== F.base; };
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

    /* ----- الحقول الأساسية ----- */
    var hasV = function () { return F.variants.length > 0; };
    var qtyIn = input(F.f.qty, { mode: 'decimal', onInput: set('qty'), dir: 'ltr' });
    var qtyField = field('الكمية', qtyIn, { hint: hasV() ? 'الكمية بتتكتب لكل لون/مقاس تحت.' : 'الرصيد الموجود في المخزن ده.' });
    var main = h('div', { cls: 'card' }, [
      field('اسم الصنف', input(F.f.name, { onInput: set('name'), max: C.LIMITS.nameMax, enter: 'next' }), { req: true }),
      h('div', { cls: 'grid2', style: 'margin-top:12px' }, [
        field('سعر البيع', input(F.f.retail, { mode: 'decimal', onInput: set('retail'), dir: 'ltr' }), { req: true }),
        field('سعر التكلفة', input(F.f.cost, { mode: 'decimal', onInput: set('cost'), dir: 'ltr' })),
        qtyField,
        field('كود الصنف عند المورد', input(F.f.supplierCode, { onInput: set('supplierCode'), max: C.LIMITS.supCodeMax, dir: 'ltr' }))
      ]),
      field('التصنيف', select(S.lists.categories, F.f.category, set('category'), '— اختار التصنيف —'), { req: true })
    ]);
    var syncQty = function () {
      qtyIn.disabled = hasV();
      if (hasV()) { qtyIn.value = ''; F.f.qty = ''; }
      qtyField.querySelector('small').textContent = hasV() ? 'الكمية بتتكتب لكل لون/مقاس تحت.' : 'الرصيد الموجود في المخزن ده.';
    };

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
    var more = h('details', { cls: 'more', open: !!(F.f.supplier && F.f.supplierCode === '') || hasV() || null }, [
      h('summary', { text: 'بيانات إضافية' }),
      h('div', { cls: 'body' }, [
        field('المورد', select(S.lists.suppliers, F.f.supplier, set('supplier'), '— من غير مورد —'), { hint: 'السيستم بيسجّل المورد وكود الصنف عنده مع بعض: لو كتبت واحد لازم التاني.' }),
        h('div', { cls: 'grid2', style: 'margin-top:12px' }, [
          field('سعر الجملة', input(F.f.wholesale, { mode: 'decimal', dir: 'ltr', onInput: set('wholesale') })),
          field('حد الطلب', input(F.f.minQty, { mode: 'decimal', dir: 'ltr', onInput: set('minQty') })),
          field('الوحدة الأساسية', input(F.f.unit, { ph: 'قطعة', onInput: set('unit') })),
          field('وحدة الرصيد', input(F.f.qtyUnit, { ph: 'فاضي = الأساسية', onInput: set('qtyUnit') }))
        ]),
        field('وحدات إضافية', input(F.f.units, { ph: 'كرتونة، دستة', onInput: set('units') }), { hint: 'أسماء الوحدات زي ما هي في السيستم وبينهم فاصلة. عدد القطع في كل وحدة بيتاخد من إعدادات الوحدات في السيستم.' }),
        h('div', { cls: 'grid2', style: 'margin-top:12px' }, [
          field('وحدة البيع الافتراضية', input(F.f.defSale, { onInput: set('defSale') })),
          field('وحدة الشراء الافتراضية', input(F.f.defPurchase, { onInput: set('defPurchase') }))
        ]),
        field('الوصف', (function () { var t = h('textarea', { rows: 3 }); t.value = F.f.description || ''; t.addEventListener('input', function () { F.f.description = t.value; saveDraft(); }); return t; })()),
        field('يباع بالجملة', seg('sellWholesale')),
        field('يظهر في المعرض', seg('gallery')),
        h('hr', { cls: 'sep' }),
        h('h3', { text: 'ألوان أو مقاسات' }),
        h('div', { cls: 'muted small', text: 'لو الصنف ليه ألوان أو مقاسات، ضيف كل واحد هنا بكميته. الأداة بتعمل باركود لكل واحد. صور الصنف بتتربط بالصنف كله.' }),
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
      var errs = C.validateItem(it, { categories: S.lists.categories, suppliers: S.lists.suppliers, photoSizes: F.photos.map(function (x) { return x.size; }) });
      var nk = C.nameKey(it.name), dup = others.filter(function (o) { return C.nameKey(o.name) === nk; })[0];
      if (nk && dup) errs.push('فيه صنف تاني بنفس الاسم في الجردة دي. لو ده لون أو مقاس منه، افتح الصنف التاني وضيفه في «ألوان أو مقاسات».');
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
          return D.saveItem(rec, F.photos.filter(function (x) { return x.isNew; }).map(function (x) { return x.id; }), F.removed);
        });
      }).then(function () {
        clearTimeout(dTimer);
        return D.kvDel('draft:' + count.id);
      }).then(function () {
        S.sticky[count.id] = { category: it.category, supplier: it.supplier };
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
      confirmBox('مسح الصنف؟', 'الصنف «' + (item.name || '') + '» وصوره هيتمسحوا من الجردة.', 'مسح الصنف', true).then(function (ok) {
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
      if (!F.cancelled && !saving && dirty()) { clearTimeout(dTimer); D.kvSet('draft:' + count.id, { itemId: F.isNew ? '' : F.id, draftKey: F.draftKey, f: F.f, variants: F.variants, photoIds: F.photos.map(function (x) { return x.id; }), removed: F.removed, at: Date.now() }); }
    };

    $app.appendChild(bar(F.isNew ? 'صنف جديد' : 'تعديل صنف', count.storeName, { onBack: back, right: item ? [h('button', { type: 'button', 'aria-label': 'مسح الصنف', onclick: delItem }, icon('trash'))] : [] }));
    $app.appendChild(page([
      F.restored ? alertBox('info', 'رجّعتلك البيانات والصور اللي ما اتحفظتش.') : null,
      errBox,
      h('div', {}, [cam, thumbs, h('div', { cls: 'row', style: 'justify-content:space-between' }, [
        h('span', { cls: 'muted small', text: 'كل ضغطة على الزرار الأبيض = صورة. الأولى هي الرئيسية، واضغط على أي صورة لترتيبها أو حذفها.' }),
        h('button', { cls: 'linkbtn', type: 'button', text: 'إضافة من الصور', onclick: function () { fileIn.click(); } })]), fileIn]),
      main, more,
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

  function loadPackageData(countId) {
    return Promise.all([D.get('counts', countId), countItems(countId)]).then(function (r) {
      var count = r[0], items = r[1];
      if (!count) throw new Error('الجردة دي مش موجودة');
      return Promise.all(items.map(function (it) { return D.photosOf(it.id); })).then(function (lists) {
        var photosByItem = {};
        items.forEach(function (it, i) {
          var byId = {}; lists[i].forEach(function (p) { byId[p.id] = p; });
          photosByItem[it.id] = (it.photoIds || []).map(function (id) { return byId[id]; }).filter(Boolean);
        });
        return { count: count, items: items, photos: photosByItem };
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
      $app.appendChild(bar('إنهاء الجرد', count.storeName));
      var body = [];
      if (!items.length) body.push(alertBox('warn', 'مفيش أصناف في الجردة دي لسه.'));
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
        var b = btn('إنهاء الجرد وتجهيز الملف', function () {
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

  /* ===================== المساعدة ===================== */

  SCREENS.help = function () {
    $app.appendChild(bar('طريقة الشغل', 'المساعدة'));
    $app.appendChild(page([
      h('div', { cls: 'card' }, [h('h2', { text: 'الجرد على الموبايل' }), h('ol', { cls: 'steps' }, [
        h('li', { text: 'ادخل باسمك وكلمة السر، واختار المخزن اللي هتجرده.' }),
        h('li', { text: 'اضغط «إضافة صنف». الكاميرا بتفتح لوحدها: كل ضغطة على الزرار الأبيض بتحفظ صورة.' }),
        h('li', { text: 'اكتب الاسم وسعر البيع والتكلفة والكمية وكود الصنف عند المورد، واختار التصنيف. باقي البيانات في «بيانات إضافية».' }),
        h('li', { text: '«حفظ وصنف جديد» بيحفظ ويفتح صنف جديد على طول، والتصنيف والمورد بيفضلوا زي ما هما.' }),
        h('li', { text: 'الباركود بتعمله الأداة لوحدها لكل صنف ولكل لون أو مقاس. مش محتاج تعمل حاجة.' }),
        h('li', { text: 'لما تخلص اضغط «إنهاء الجرد». الأداة بتفحص البيانات، وبعدين بتعمل ملف واحد مضغوط فيه ملف Excel والصور، وتقدر تشاركه أو تنزّله.' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'الرفع على السيستم' }), h('ol', { cls: 'steps' }, [
        h('li', { text: 'في السيستم اتأكد الأول إن التصنيفات والموردين والمخازن والوحدات موجودين بنفس الأسماء اللي في الأداة.' }),
        h('li', { text: 'فك ملف الجردة على الكمبيوتر.' }),
        h('li', { text: 'من «الاستيراد والتصدير» ← مربع «الأصناف بكل بياناتها والرصيد الافتتاحي»: ارفع ملف الأصناف، شوف الفحص، صحّح أي خطأ، وبعدين «حفظ».' }),
        h('li', { text: 'بعد ما الأصناف تتحفظ: في مربع «رفع صور الأصناف بالجملة» اختار كل الصور اللي في فولدر صور_1 وارفعها. لو فيه صور_2 ارفعه لوحده بعده.' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'حاجات مهمة' }), h('ul', { cls: 'steps' }, [
        h('li', { text: 'الأداة للأصناف الجديدة: الصنف اللي اسمه موجود في السيستم بيتخطى، ورصيده مش بيتسجل.' }),
        h('li', { text: 'ماترفعش نفس الصور مرتين، السيستم بيضيفها تاني للصنف.' }),
        h('li', { text: 'أقصى 12 صورة للصنف كله (السيستم بيربط الصور بالصنف، مش باللون أو المقاس).' }),
        h('li', { text: 'البيانات محفوظة على الموبايل ده بس. ماتمسحش بيانات المتصفح أو الأداة قبل ما ترفع الجردة.' }),
        h('li', { text: 'الأداة بتشتغل من غير نت بعد أول فتح. النت محتاجه بس علشان تبعت الملف.' })])]),
      h('div', { cls: 'card' }, [h('h2', { text: 'التثبيت على الموبايل' }), h('ul', { cls: 'steps' }, [
        h('li', { text: 'أندرويد (Chrome): من القايمة (⋮) اختار «تثبيت التطبيق» أو «إضافة إلى الشاشة الرئيسية».' }),
        h('li', { text: 'آيفون (Safari): زرار المشاركة ← «إضافة إلى الشاشة الرئيسية». على الآيفون الصور بتتحفظ JPG لأن Safari مابيعملش WebP، والسيستم بيقبلها عادي.' })])]),
      h('p', { cls: 'center muted small', text: 'النسخة ' + APP_VERSION })
    ]));
  };

  /* ===================== الإعدادات (المدير) ===================== */

  function needAdmin() { if (!S.admin) { root(S.user ? 'home' : 'login'); return false; } return true; }
  SCREENS.admin = function () {
    if (!needAdmin()) return;
    return Promise.all([users(), loadLists(), D.all('counts')]).then(function (r) {
      var nUsers = r[0].filter(function (u) { return u.active !== false && u.hash; }).length;
      var row = function (title, sub, fn, warn) {
        return h('button', { cls: 'li', type: 'button', onclick: fn }, [h('div', { cls: 'grow' }, [h('div', { cls: 't', text: title }), h('div', { cls: 's', text: sub })]), warn ? h('span', { cls: 'badge err', text: warn }) : null]);
      };
      $app.appendChild(bar('إعدادات الأداة', 'المدير', { onBack: function () { S.admin = false; home(); } }));
      $app.appendChild(page([
        (!nUsers || !S.lists.stores.length || !S.lists.categories.length) ? alertBox('info', 'علشان الموظفين يبدأوا: ضيف المستخدمين، والمخازن، والتصنيفات (والموردين لو هتسجّل كود المورد). الأسماء لازم تكون زي السيستم بالحرف.') : null,
        h('div', { cls: 'list' }, [
          row('المستخدمين', nUsers + ' مستخدم نشط', function () { go('adminUsers'); }, nUsers ? null : 'فاضي'),
          row('المخازن', S.lists.stores.length + ' مخزن', function () { go('adminList', { type: 'stores' }); }, S.lists.stores.length ? null : 'فاضي'),
          row('التصنيفات', S.lists.categories.length + ' تصنيف', function () { go('adminList', { type: 'categories' }); }, S.lists.categories.length ? null : 'فاضي'),
          row('الموردين', S.lists.suppliers.length + ' مورد', function () { go('adminList', { type: 'suppliers' }); }),
          row('الجردات على الجهاز', r[2].length + ' جردة', function () { go('adminCounts'); }),
          row('الجهاز والباركود', 'كود الجهاز ' + S.deviceCode, function () { go('adminDevice'); }),
          row('كلمة سر المدير', 'تغيير كلمة السر', changeAdminPw)
        ]),
        btn('خروج من الإعدادات', function () { S.admin = false; home(); }, 'block ghost', 'out')
      ]));
    });
  };

  SCREENS.adminUsers = function () {
    if (!needAdmin()) return;
    return users().then(function (list) {
      var name = input('', { max: 60 }), pw = input('', { type: 'password', ac: 'new-password' }), msg = h('div');
      var add = btn('إضافة المستخدم', function () {
        clear(msg);
        var n = C.str(name.value).replace(/\s+/g, ' ');
        if (!n) return msg.appendChild(alertBox('err', 'اكتب الاسم'));
        if (list.some(function (u) { return C.nameKey(u.name) === C.nameKey(n); })) return msg.appendChild(alertBox('err', 'الاسم ده موجود'));
        if (pw.value.length < 4) return msg.appendChild(alertBox('err', 'كلمة السر 4 حروف أو أرقام على الأقل'));
        var salt = newSalt();
        hashPw(pw.value, salt).then(function (hash) { return D.put('users', { id: C.uuid(), name: n, salt: salt, hash: hash, active: true, createdAt: Date.now() }); })
          .then(function () { toast('اتضاف ' + n); go('adminUsers', {}, true); }).catch(function (e) { msg.appendChild(alertBox('err', errMsg(e))); });
      }, 'block', 'plus');
      var box = h('div', { cls: 'list' });
      list.forEach(function (u) {
        box.appendChild(h('button', { cls: 'li', type: 'button', onclick: function () { userMenu(u); } }, [h('div', { cls: 'grow' }, [h('div', { cls: 't', text: u.name }), h('div', { cls: 's', text: u.active === false ? 'موقوف' : 'نشط' })])]));
      });
      $app.appendChild(bar('المستخدمين', 'إعدادات الأداة'));
      $app.appendChild(page([
        list.length ? box : h('div', { cls: 'card empty-state', text: 'مفيش مستخدمين لسه.' }),
        h('div', { cls: 'card' }, [h('h2', { text: 'مستخدم جديد' }), field('الاسم', name, { req: true }), field('كلمة السر', pw, { req: true, hint: 'قولها للموظف. تقدر تغيّرها بعدين.' }), msg, h('div', { style: 'margin-top:12px' }, add)]),
        h('p', { cls: 'muted small', text: 'كلمات السر محفوظة مشفّرة على الموبايل ده بس. الغرض منها إن كل جردة تتسجل باسم اللي عملها.' })
      ]));
    });
  };
  function userMenu(u) {
    sheet(u.name, null, [
      { text: 'تغيير كلمة السر', value: 'pw' },
      { text: u.active === false ? 'تفعيل المستخدم' : 'إيقاف المستخدم', value: 'toggle', cls: 'ghost' },
      { text: 'حذف المستخدم', value: 'del', cls: 'danger' },
      { text: 'رجوع', value: null, cls: 'ghost' }]).then(function (a) {
      if (a === 'toggle') { u.active = u.active === false; D.put('users', u).then(function () { go('adminUsers', {}, true); }); }
      if (a === 'del') confirmBox('حذف ' + u.name + '؟', 'جرداته اللي على الجهاز هتفضل موجودة باسمه.', 'حذف', true).then(function (ok) { if (ok) D.del('users', u.id).then(function () { go('adminUsers', {}, true); }); });
      if (a === 'pw') {
        var pw = input('', { type: 'password', ac: 'new-password' });
        sheet('كلمة سر جديدة لـ ' + u.name, field('كلمة السر', pw), [{ text: 'حفظ', value: true, check: function () { if (pw.value.length < 4) { toast('4 حروف أو أرقام على الأقل'); return false; } return true; } }, { text: 'رجوع', cls: 'ghost', value: false }]).then(function (ok) {
          if (!ok) return;
          u.salt = newSalt();
          hashPw(pw.value, u.salt).then(function (hash) { u.hash = hash; return D.put('users', u); }).then(function () { toast('اتغيرت كلمة السر'); });
        });
      }
    });
  }

  var LIST_INFO = {
    stores: { t: 'المخازن', one: 'مخزن', cols: ['اسم المخزن', 'المخزن', 'الاسم'], hint: 'من السيستم: «الاستيراد والتصدير» ← تصدير «المخازن والفروع».' },
    categories: { t: 'التصنيفات', one: 'تصنيف', cols: ['اسم التصنيف', 'التصنيف', 'الاسم'], hint: 'من السيستم: «الاستيراد والتصدير» ← تصدير «التصنيفات».' },
    suppliers: { t: 'الموردين', one: 'مورد', cols: ['اسم المورد', 'المورد', 'الاسم'], hint: 'من السيستم: «الاستيراد والتصدير» ← تصدير «الموردون».' }
  };
  function splitNames(text) {
    var out = [], seen = {};
    String(text || '').split(/\r?\n/).forEach(function (x) { var n = C.str(x).replace(/\s+/g, ' '); var k = C.nameKey(n); if (n && !seen[k]) { seen[k] = 1; out.push(n); } });
    return out;
  }
  function namesFromSheet(rows, cols) {
    while (rows.length && !rows[0].some(function (x) { return C.str(x); })) rows.shift();
    if (!rows.length) return [];
    var head = rows[0].map(function (x) { return C.str(x).replace(/[*\s:]/g, ''); });
    var ci = -1;
    cols.some(function (c) { var i = head.indexOf(c.replace(/\s/g, '')); if (i !== -1) { ci = i; return true; } return false; });
    var active = head.indexOf('نشط'), start = 1;
    if (ci === -1) { ci = 0; start = 0; } // ملف من غير عناوين: أول عمود
    return rows.slice(start).filter(function (r) { return active === -1 || C.str(r[active]) !== 'لا'; }).map(function (r) { return C.str(r[ci]); }).filter(Boolean);
  }
  SCREENS.adminList = function (p) {
    if (!needAdmin()) return;
    var info = LIST_INFO[p.type];
    return D.get('lists', p.type).then(function (rec) {
      var names = (rec && rec.names) || [];
      var ta = h('textarea', { rows: 12, style: 'min-height:240px' }); ta.value = names.join('\n');
      var msg = h('div'), countLbl = h('span', { cls: 'muted small' });
      var upd = function () { countLbl.textContent = splitNames(ta.value).length + ' ' + info.one; };
      ta.addEventListener('input', upd); upd();
      var fileIn = h('input', { type: 'file', accept: '.xlsx,.csv', style: 'display:none' });
      fileIn.addEventListener('change', function () {
        var f = fileIn.files && fileIn.files[0]; fileIn.value = ''; if (!f) return;
        clear(msg);
        X.readFile(f).then(function (rows) {
          var got = namesFromSheet(rows, info.cols);
          if (!got.length) throw new Error('مالقيتش أسماء في الملف');
          var cur = splitNames(ta.value), keys = {}; cur.forEach(function (n) { keys[C.nameKey(n)] = 1; });
          var add = got.filter(function (n) { if (keys[C.nameKey(n)]) return false; keys[C.nameKey(n)] = 1; return true; });
          ta.value = cur.concat(add).join('\n'); upd();
          msg.appendChild(alertBox('ok', 'اتضاف ' + add.length + ' اسم من الملف. راجع القايمة واضغط «حفظ القايمة».'));
        }).catch(function (e) { msg.appendChild(alertBox('err', errMsg(e))); });
      });
      $app.appendChild(bar(info.t, 'إعدادات الأداة'));
      $app.appendChild(page([
        h('div', { cls: 'card' }, [
          h('p', { cls: 'muted small', style: 'margin-top:0', text: 'اسم في كل سطر، مكتوب زي السيستم بالحرف. أسهل طريقة: صدّر الجدول من السيستم واستورده هنا. ' + info.hint }),
          ta, h('div', { cls: 'row', style: 'justify-content:space-between;margin-top:6px' }, [countLbl, h('button', { cls: 'linkbtn', type: 'button', text: 'استيراد من ملف Excel', onclick: function () { fileIn.click(); } })]), fileIn, msg])
      ]));
      $app.appendChild(h('div', { cls: 'actions' }, [btn('حفظ القايمة', function () {
        var list = splitNames(ta.value);
        D.put('lists', { type: p.type, names: list, at: Date.now() }).then(loadLists).then(function () { toast('اتحفظت ' + info.t + ' (' + list.length + ')'); back(); });
      }, '', 'check')]));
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
  function changeAdminPw() {
    var o = input('', { type: 'password', ac: 'current-password' }), a = input('', { type: 'password', ac: 'new-password' }), b = input('', { type: 'password', ac: 'new-password' });
    sheet('كلمة سر المدير', [field('كلمة السر الحالية', o), field('الجديدة', a), field('تأكيد الجديدة', b)], [{ text: 'حفظ', value: true }, { text: 'رجوع', cls: 'ghost', value: false }]).then(function (ok) {
      if (!ok) return;
      if (a.value.length < 6) return toast('6 حروف أو أرقام على الأقل');
      if (a.value !== b.value) return toast('الجديدة والتأكيد مش زي بعض');
      D.kvGet('admin').then(function (ad) { return checkPw(o.value, ad.salt, ad.hash); }).then(function (good) {
        if (!good) return toast('كلمة السر الحالية غلط');
        var salt = newSalt();
        return hashPw(a.value, salt).then(function (hash) { return D.kvSet('admin', { salt: salt, hash: hash }); }).then(function () { toast('اتغيرت كلمة سر المدير'); });
      });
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
      return Promise.all([D.kvGet('admin'), D.kvGet('deviceCode', ''), D.kvGet('session'), loadLists(), D.all('kv')]);
    }).then(function (r) {
      S.deviceCode = r[1] || '';
      var drafts = r[4].filter(function (x) { return /^draft:/.test(x.k) && x.v && x.v.draftKey; }).map(function (x) { return x.v.draftKey; });
      D.cleanupDrafts(drafts).catch(function () {});
      if (!r[0] || !S.deviceCode) return root('setup');
      var sess = r[2];
      if (sess && Date.now() - sess.at < SESSION_HOURS * 3600e3) {
        return D.get('users', sess.userId).then(function (u) {
          if (u && u.active !== false && u.hash) { S.user = { id: u.id, name: u.name }; root('home'); } else root('login');
        });
      }
      root('login');
    }).catch(function (e) { clear($app); $app.appendChild(h('div', { cls: 'page' }, alertBox('err', errMsg(e)))); });
  }
  boot();
})();
