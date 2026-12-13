/* أداة الجرد — الربط المباشر بالسيستم (من غير واجهة)
 * الطلبات POST بنوع text/plain والتوكن جوه الجسم: ده "طلب بسيط" للمتصفح، فمفيش preflight،
 * وجوجل بيرجّع الرد بعد تحويلة (redirect) المتصفح بيمشي وراها لوحده.
 * الرفع يدوي بس (المستخدم بيدوس «رفع»). الأصناف بتتبعت مجموعات، بفاصل بين الطلبات،
 * وبتستنى وتعيد لو جوجل قال استنى أو النت قطع، وتقدر تكمّل من مكان ما وقفت.
 */
(function (root) {
  'use strict';
  var C = root.WTCore || (typeof require === 'function' ? require('./core.js') : null);

  var DEF = {
    batchItems: 8,          // أصناف في الطلب الواحد (السيستم بيبعت قيمته في intake_batch_items)
    maxBatchBytes: 8e6,     // أقصى حجم صور جديدة في الطلب الواحد (قبل base64)
    gapMs: 250,             // انتظار بعد كل رد قبل الطلب اللي بعده (intake_push_gap_ms)
    minIntervalMs: 1250,    // أقل وقت بين بداية طلبين = 48 طلب في الدقيقة (60 حد جوجل − 20%)
    concurrency: 2,         // طلبين في نفس الوقت بالكتير
    maxTries: 5,            // محاولات للطلب لو النت قطع أو جوجل قال استنى
    backoff: [2000, 4000, 8000, 16000],
    itemRetries: 3          // إعادة نفس الصنف لو السيرفر قال كمّل بعدين أو طلب الصور تاني
  };

  // رابط النشر بتاع Apps Script (آخره /exec). حسابات Workspace رابطها فيه /a/macros/<الدومين>/
  function isUrl(u) { return /^https:\/\/script\.google\.com\/(a\/macros\/[A-Za-z0-9.-]+\/|macros\/)s\/[A-Za-z0-9_-]{20,}\/exec$/.test(String(u || '').trim()); }

  /** طلب واحد. بيرجّع رد السيستم، أو { ok:false, net:true } لو مفيش اتصال. */
  function call(url, action, token, payload, fetchFn) {
    var f = fetchFn || (root.fetch && root.fetch.bind(root));
    if (!isUrl(url)) return Promise.resolve({ ok: false, error: 'رابط السيستم مش مظبوط. افتح «رابط السيستم» وصلّحه.', config: true });
    var body = JSON.stringify({ action: action, token: token || '', payload: payload || {} });
    return Promise.resolve().then(function () {
      return f(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: body, redirect: 'follow', credentials: 'omit', cache: 'no-store' });
    }).then(function (r) {
      if (!r.ok) return { ok: false, net: true, error: 'السيستم رد بخطأ ' + r.status };
      return r.text().then(function (t) {
        try { var j = JSON.parse(t); return j && typeof j === 'object' ? j : { ok: false, error: 'رد غير مفهوم من السيستم' }; }
        catch (e) { return { ok: false, net: /<html/i.test(t), error: /<html/i.test(t) ? 'السيستم رجّع صفحة بدل البيانات. اتأكد إن النشر «Anyone» وإن الرابط آخره /exec' : 'رد غير مفهوم من السيستم' }; }
      });
    }, function () { return { ok: false, net: true, error: 'مفيش اتصال بالسيستم' }; });
  }

  /** بيانات الصنف زي صفوف ملف الاستيراد بالظبط (السيستم بيفحصها بنفس فحص الاستيراد). */
  function itemData(item, storeName) {
    var rows = C.itemRows(item, storeName);
    rows.forEach(function (r) { r[5] = ''; r[17] = ''; }); // الباركود والصور: السيستم بيعملهم
    var d = { headers: C.HEADERS.slice(), rows: rows };
    var pr = C.itemPrices(item); if (pr.length) d.prices = pr; // v2.1: سعر كل وحدة في كل قايمة
    // v2.1: الوحدات بالاسم والعدد (زي شاشة الصنف في السيستم). الوحدة اللي مش موجودة السيستم بيعملها عند الاعتماد
    if (C.str(item.unit)) d.unit_spec = { base: C.str(item.unit), extra: (item.extra || []).map(function (u) { return { kind: C.str(u.kind), factor: C.num(u.factor) }; }) };
    return d;
  }
  /** v2.1: فاتورة المشتريات اللي الصنف جه عليها (الكمية بتتسجل على مسودة الفاتورة في السيستم). */
  function itemPurchase(item) {
    var no = C.str(item && item.invoice);
    return no ? { invoice_no: no, supplier: C.str(item.supplier) } : null;
  }

  /** الأصناف اللي لسه محتاجة رفع. */
  function needsPush(item) {
    var s = item && item.sync;
    if (!item || item.exportedAt) return false;
    if (!s) return true;
    return s.status === 'new' || s.status === 'error';
  }

  /**
   * رفع الأصناف.
   * o.items: [{ uuid, data, photos:[photoId...], saved:[photoId اترفعت قبل كده], bytes:{photoId: حجم} }]
   * o.loadPhoto(uuid, photoId) → Promise(dataUrl)
   * o.onResult(item, res) → Promise   (بيتنادى لكل صنف رجع رده، حتى لو فيه خطأ)
   * بيرجّع { sent, failed, stopped: null|'auth'|'net'|'denied'|'config'|'cancel', error, requests, ms }
   */
  function push(o) {
    var cfg = {}; Object.keys(DEF).forEach(function (k) { cfg[k] = o[k] === undefined || o[k] === null ? DEF[k] : o[k]; });
    cfg.batchItems = Math.max(1, Math.min(20, cfg.batchItems | 0 || DEF.batchItems));
    var sleep = o.sleep || function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
    var now = o.now || function () { return Date.now(); };
    var t0 = now();
    var queue = (o.items || []).map(function (it) { return { it: it, tries: 0 }; });
    var total = queue.length, out = { sent: 0, failed: 0, stopped: null, error: '', requests: 0, ms: 0 };
    var nextStart = 0, lastEnd = 0, gate = Promise.resolve();

    var progress = function () { if (o.onProgress) try { o.onProgress({ done: out.sent + out.failed, total: total, sent: out.sent, failed: out.failed }); } catch (e) {} };
    var stop = function (why, msg) { if (!out.stopped) { out.stopped = why; out.error = msg || ''; } };
    var cancelled = function () { if (o.isCancelled && o.isCancelled()) stop('cancel'); return !!out.stopped; };

    // دور البداية: طلب ورا التاني بفاصل minInterval، وبعد آخر رد بـ gap
    var waitTurn = function () {
      var p = gate.then(function () {
        var t = now(), at = Math.max(nextStart, lastEnd ? lastEnd + cfg.gapMs : 0);
        var w = at > t ? at - t : 0;
        return (w ? sleep(w) : Promise.resolve()).then(function () { nextStart = now() + cfg.minIntervalMs; });
      });
      gate = p;
      return p;
    };

    var take = function () {
      var b = [], bytes = 0;
      while (queue.length && b.length < cfg.batchItems) {
        var q = queue[0], it = q.it, add = 0;
        (it.photos || []).forEach(function (pid) { if ((it.saved || []).indexOf(pid) === -1) add += (it.bytes && it.bytes[pid]) || 300000; });
        if (b.length && bytes + add > cfg.maxBatchBytes) break;
        bytes += add; b.push(queue.shift());
      }
      return b;
    };

    var build = function (batch) {
      return Promise.all(batch.map(function (q) {
        var it = q.it;
        return Promise.all((it.photos || []).map(function (pid) {
          if ((it.saved || []).indexOf(pid) !== -1) return { id: pid };
          return Promise.resolve(o.loadPhoto(it.uuid, pid)).then(function (d) { return d ? { id: pid, data_url: d } : { id: pid }; });
        })).then(function (ph) { var o = { uuid: it.uuid, data: it.data, photos: ph }; if (it.purchase) o.purchase = it.purchase; return o; });
      }));
    };

    var finish = function (q, res) {
      var it = q.it;
      (res.photos_saved || []).forEach(function (pid) { it.saved = it.saved || []; if (it.saved.indexOf(pid) === -1) it.saved.push(pid); });
      if (res.ok) out.sent++; else out.failed++;
      progress();
      return Promise.resolve(o.onResult ? o.onResult(it, res) : null);
    };

    var handle = function (batch, r) {
      if (r.auth || r.denied || r.config) {
        queue = batch.concat(queue); // الأصناف دي مااترفعتش: تفضل زي ما هي للمرة الجاية
        stop(r.auth ? 'auth' : r.denied ? 'denied' : 'config', r.error || (r.auth ? 'لازم تدخل تاني' : ''));
        return Promise.resolve(false);
      }
      if (!r.ok) {
        // خطأ في الطلب كله (مش صنف معيّن): كل الأصناف ترجع بالخطأ
        return batch.reduce(function (p, q) { return p.then(function () { return finish(q, { ok: false, error: r.error || 'تعذّر الرفع' }); }); }, Promise.resolve()).then(function () { return true; });
      }
      var by = {}; ((r.data && r.data.results) || []).forEach(function (x) { by[String(x.uuid)] = x; });
      var again = [];
      return batch.reduce(function (p, q) {
        return p.then(function () {
          var res = by[q.it.uuid] || { ok: false, retry: true };
          (res.photos_saved || []).forEach(function (pid) { q.it.saved = q.it.saved || []; if (q.it.saved.indexOf(pid) === -1) q.it.saved.push(pid); });
          if (res.need_photos) q.it.saved = (q.it.saved || []).filter(function (pid) { return res.need_photos.indexOf(pid) === -1; });
          if ((res.retry || res.need_photos) && q.tries < cfg.itemRetries) { q.tries++; again.push(q); return; }
          if (res.retry) res = { ok: false, error: 'السيستم مشغول. دوس «رفع» تاني بعد شوية.' };
          return finish(q, res);
        });
      }, Promise.resolve()).then(function () { queue = again.concat(queue); return true; });
    };

    var worker = function () {
      if (cancelled() || !queue.length) return Promise.resolve();
      var batch = take(), tries = 0;
      var attempt = function () {
        if (cancelled()) { queue = batch.concat(queue); return Promise.resolve(); }
        return waitTurn().then(function () { return build(batch); }).then(function (items) {
          if (cancelled()) { queue = batch.concat(queue); return null; }
          out.requests++;
          return call(o.url, 'intakeSubmit', o.token, { items: items }, o.fetch);
        }).then(function (r) {
          if (r === null) return;
          lastEnd = now();
          if (r.net || r.busy) {
            tries++;
            if (tries >= cfg.maxTries) { queue = batch.concat(queue); stop('net', r.error || 'مفيش اتصال بالسيستم'); return; }
            return sleep(cfg.backoff[Math.min(tries - 1, cfg.backoff.length - 1)]).then(attempt);
          }
          return handle(batch, r);
        });
      };
      return attempt().then(worker);
    };

    progress();
    var ws = []; for (var i = 0; i < Math.max(1, cfg.concurrency); i++) ws.push(worker());
    return Promise.all(ws).then(function () {
      out.ms = now() - t0;
      out.left = queue.length;
      return out;
    });
  }

  /** اعتماد أصناف (المدير). بيبعت الأرقام على دفعات، وبيكمّل اللي السيرفر قال لسه. */
  function approve(o) {
    var sleep = o.sleep || function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
    var ids = (o.ids || []).slice(), out = { approved: [], failed: [], stopped: null, error: '' }, total = ids.length, tries = 0;
    var step = function () {
      if (!ids.length) return Promise.resolve(out);
      if (o.isCancelled && o.isCancelled()) { out.stopped = 'cancel'; out.left = ids.length; return Promise.resolve(out); }
      var chunk = ids.slice(0, o.chunk || 60);
      return call(o.url, 'intakeApprove', o.token, { ids: chunk }, o.fetch).then(function (r) {
        if (r.auth || r.denied || r.config) { out.stopped = r.auth ? 'auth' : r.denied ? 'denied' : 'config'; out.error = r.error; out.left = ids.length; return out; }
        if (r.net || r.busy) {
          tries++;
          if (tries >= 5) { out.stopped = 'net'; out.error = r.error; out.left = ids.length; return out; }
          return sleep([2000, 4000, 8000, 16000][Math.min(tries - 1, 3)]).then(step);
        }
        if (!r.ok) { out.stopped = 'error'; out.error = r.error; out.left = ids.length; return out; }
        tries = 0;
        var d = r.data || {}, rem = d.remaining || [];
        out.approved = out.approved.concat(d.approved || []); out.failed = out.failed.concat(d.failed || []);
        var doneIds = chunk.filter(function (x) { return rem.indexOf(x) === -1; });
        ids = rem.concat(ids.slice(chunk.length));
        if (!doneIds.length && rem.length) { out.stopped = 'error'; out.error = 'السيستم ماقدرش يكمّل'; out.left = ids.length; return out; }
        if (o.onProgress) try { o.onProgress({ done: total - ids.length, total: total }); } catch (e) {}
        return step();
      });
    };
    return step();
  }

  var api = { DEF: DEF, isUrl: isUrl, call: call, itemData: itemData, itemPurchase: itemPurchase, needsPush: needsPush, push: push, approve: approve };
  root.WTSync = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : this);
