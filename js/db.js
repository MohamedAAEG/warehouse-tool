/* أداة الجرد — التخزين على الجهاز (IndexedDB)
 * كل البيانات والصور على الموبايل نفسه، ومفيش أي اتصال بسيرفر.
 */
(function (root) {
  'use strict';
  var NAME = 'warehouse-count-tool', VERSION = 1, dbp = null;
  var LS_COUNTER = 'wt.barcodeNext'; // نسخة تانية من العداد علشان مايرجعش لورا أبدًا

  function open() {
    if (dbp) return dbp;
    dbp = new Promise(function (resolve, reject) {
      var rq = indexedDB.open(NAME, VERSION);
      rq.onupgradeneeded = function () {
        var db = rq.result;
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv', { keyPath: 'k' });
        if (!db.objectStoreNames.contains('users')) db.createObjectStore('users', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('lists')) db.createObjectStore('lists', { keyPath: 'type' });
        if (!db.objectStoreNames.contains('counts')) db.createObjectStore('counts', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('items')) { var it = db.createObjectStore('items', { keyPath: 'id' }); it.createIndex('countId', 'countId'); }
        if (!db.objectStoreNames.contains('photos')) { var ph = db.createObjectStore('photos', { keyPath: 'id' }); ph.createIndex('owner', 'owner'); }
      };
      rq.onsuccess = function () { var db = rq.result; db.onversionchange = function () { db.close(); }; resolve(db); };
      rq.onerror = function () { reject(rq.error || new Error('تعذّر فتح التخزين على الجهاز')); };
      rq.onblocked = function () { reject(new Error('اقفل الأداة من أي تاب تاني وافتحها تاني')); };
    });
    return dbp;
  }
  function req(r) { return new Promise(function (res, rej) { r.onsuccess = function () { res(r.result); }; r.onerror = function () { rej(r.error); }; }); }
  function tx(stores, mode, fn) {
    return open().then(function (db) {
      return new Promise(function (resolve, reject) {
        var t = db.transaction(stores, mode), out;
        t.oncomplete = function () { resolve(out); };
        t.onerror = function () { reject(t.error || new Error('خطأ في التخزين')); };
        t.onabort = function () { reject(t.error || new Error('اتلغت عملية التخزين')); };
        Promise.resolve(fn(t)).then(function (v) { out = v; }, function (e) { try { t.abort(); } catch (x) {} reject(e); });
      });
    });
  }
  function get(store, key) { return tx([store], 'readonly', function (t) { return req(t.objectStore(store).get(key)); }); }
  function put(store, val) { return tx([store], 'readwrite', function (t) { return req(t.objectStore(store).put(val)); }); }
  function del(store, key) { return tx([store], 'readwrite', function (t) { return req(t.objectStore(store).delete(key)); }); }
  function all(store) { return tx([store], 'readonly', function (t) { return req(t.objectStore(store).getAll()); }); }
  function byIndex(store, index, value) { return tx([store], 'readonly', function (t) { return req(t.objectStore(store).index(index).getAll(value)); }); }

  function kvGet(k, def) { return get('kv', k).then(function (r) { return r ? r.v : def; }); }
  function kvSet(k, v) { return put('kv', { k: k, v: v }); }
  function kvDel(k) { return del('kv', k); }

  function lsCounter() { try { return Number(localStorage.getItem(LS_COUNTER)) || 0; } catch (e) { return 0; } }
  function lsSetCounter(n) { try { if (n > lsCounter()) localStorage.setItem(LS_COUNTER, String(n)); } catch (e) {} }

  /** يحجز n رقم من العداد (مرة واحدة، جوه transaction). بيرجّع أول رقم. العداد مايرجعش لورا. */
  function reserveCounter(n) {
    var ls = lsCounter();
    return tx(['kv'], 'readwrite', function (t) {
      var s = t.objectStore('kv');
      return req(s.get('barcodeNext')).then(function (r) {
        var next = Math.max(r ? Number(r.v) || 1 : 1, ls || 1, 1);
        return req(s.put({ k: 'barcodeNext', v: next + n })).then(function () { return next; });
      });
    }).then(function (first) { lsSetCounter(first + n); return first; });
  }
  function peekCounter() { return kvGet('barcodeNext', 1).then(function (v) { return Math.max(Number(v) || 1, lsCounter() || 1); }); }
  /** رفع العداد يدوي (للأمام بس). */
  function raiseCounter(to) {
    return tx(['kv'], 'readwrite', function (t) {
      var s = t.objectStore('kv');
      return req(s.get('barcodeNext')).then(function (r) {
        var cur = Math.max(r ? Number(r.v) || 1 : 1, lsCounter() || 1);
        if (!(to > cur)) throw new Error('الرقم الجديد لازم يكون أكبر من ' + cur);
        return req(s.put({ k: 'barcodeNext', v: to })).then(function () { return to; });
      });
    }).then(function (v) { lsSetCounter(v); return v; });
  }

  /** حفظ صنف + ربط صوره الجديدة + مسح صوره اللي اتشالت، في عملية واحدة. */
  function saveItem(item, linkPhotoIds, removePhotoIds) {
    return tx(['items', 'photos'], 'readwrite', function (t) {
      var ps = t.objectStore('photos'), jobs = [];
      (linkPhotoIds || []).forEach(function (id) {
        jobs.push(req(ps.get(id)).then(function (p) { if (p) { p.owner = item.id; p.draft = ''; return req(ps.put(p)); } }));
      });
      (removePhotoIds || []).forEach(function (id) { jobs.push(req(ps.delete(id))); });
      jobs.push(req(t.objectStore('items').put(item)));
      return Promise.all(jobs);
    });
  }
  function deleteItem(item) {
    return tx(['items', 'photos'], 'readwrite', function (t) {
      var ps = t.objectStore('photos');
      return req(ps.index('owner').getAllKeys(item.id)).then(function (keys) {
        return Promise.all(keys.map(function (k) { return req(ps.delete(k)); }).concat([req(t.objectStore('items').delete(item.id))]));
      });
    });
  }
  function deleteCount(countId) {
    return byIndex('items', 'countId', countId).then(function (items) {
      return items.reduce(function (p, it) { return p.then(function () { return deleteItem(it); }); }, Promise.resolve());
    }).then(function () { return del('counts', countId); });
  }
  function photosOf(owner) { return byIndex('photos', 'owner', owner); }
  function photoMeta(owner) { // من غير الصور نفسها (أخف للعرض)
    return photosOf(owner).then(function (l) { return l.map(function (p) { return { id: p.id, size: p.size, type: p.type }; }); });
  }

  /** يمسح صور المسودات اللي مالهاش مسودة محفوظة (لو الأداة اتقفلت فجأة قبل كده). */
  function cleanupDrafts(keepKeys) {
    var keep = {}; (keepKeys || []).forEach(function (k) { keep['draft:' + k] = 1; });
    return tx(['photos'], 'readwrite', function (t) {
      var idx = t.objectStore('photos').index('owner'), range = IDBKeyRange.bound('draft:', 'draft:￿');
      return new Promise(function (resolve, reject) {
        var n = 0, rq = idx.openCursor(range);
        rq.onsuccess = function () {
          var c = rq.result;
          if (!c) return resolve(n);
          if (!keep[c.key]) { c.delete(); n++; }
          c.continue();
        };
        rq.onerror = function () { reject(rq.error); };
      });
    });
  }

  function estimate() {
    if (navigator.storage && navigator.storage.estimate) return navigator.storage.estimate();
    return Promise.resolve(null);
  }
  function persist() {
    if (navigator.storage && navigator.storage.persist) return navigator.storage.persisted().then(function (p) { return p || navigator.storage.persist(); }).catch(function () { return false; });
    return Promise.resolve(false);
  }

  root.WTDB = { open: open, get: get, put: put, del: del, all: all, byIndex: byIndex, kvGet: kvGet, kvSet: kvSet, kvDel: kvDel,
    reserveCounter: reserveCounter, peekCounter: peekCounter, raiseCounter: raiseCounter,
    saveItem: saveItem, deleteItem: deleteItem, deleteCount: deleteCount, photosOf: photosOf, photoMeta: photoMeta, cleanupDrafts: cleanupDrafts,
    estimate: estimate, persist: persist };
})(typeof self !== 'undefined' ? self : this);
