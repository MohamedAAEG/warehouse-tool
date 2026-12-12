/* أداة الجرد — الكاميرا وتصغير الصور
 * كل صورة بتتصغّر على الموبايل: أطول ضلع 1600 بكسل، WebP (أو JPG على الآيفون)، وأقل من 1 ميجا.
 */
(function (root) {
  'use strict';
  var MAX_SIDE = 1600, TARGET = 350 * 1024, HARD = 1024 * 1024 - 1;
  var stream = null, webpOk = null;

  function supported() { return !!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia); }

  function start(video) {
    if (!supported()) return Promise.reject(new Error('الكاميرا مش متاحة في المتصفح ده. استخدم «إضافة من الصور»'));
    stop();
    return navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1440 } } })
      .then(function (s) {
        stream = s;
        video.setAttribute('playsinline', ''); video.muted = true;
        video.srcObject = s;
        return video.play().catch(function () {});
      })
      .catch(function (e) {
        var n = e && e.name;
        if (n === 'NotAllowedError' || n === 'SecurityError') throw new Error('الأداة محتاجة إذن الكاميرا. افتح إعدادات المتصفح واسمح بالكاميرا للموقع ده');
        if (n === 'NotFoundError' || n === 'OverconstrainedError') throw new Error('مش لاقي كاميرا على الجهاز');
        if (n === 'NotReadableError') throw new Error('الكاميرا مستخدمة في تطبيق تاني. اقفله وجرّب تاني');
        throw new Error('تعذّر فتح الكاميرا');
      });
  }
  function stop() {
    if (stream) { stream.getTracks().forEach(function (t) { try { t.stop(); } catch (e) {} }); stream = null; }
  }
  function active() { return !!(stream && stream.getVideoTracks().some(function (t) { return t.readyState === 'live'; })); }

  function canvasFor(w, h) {
    var s = Math.min(1, MAX_SIDE / Math.max(w, h));
    var c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(w * s)); c.height = Math.max(1, Math.round(h * s));
    return c;
  }
  function toBlob(c, type, q) { return new Promise(function (res) { c.toBlob(function (b) { res(b); }, type, q); }); }

  /** يضغط الكانفاس: WebP لو المتصفح بيدعمه، وإلا JPG. بيصغّر الجودة لحد ما الحجم ينزل. */
  function encode(c) {
    var type = webpOk === false ? 'image/jpeg' : 'image/webp';
    var qs = [0.82, 0.74, 0.66, 0.58, 0.5, 0.42];
    function tryQ(i, canvas) {
      return toBlob(canvas, type, qs[i]).then(function (b) {
        if (!b) throw new Error('تعذّر حفظ الصورة');
        if (type === 'image/webp' && b.type !== 'image/webp') { webpOk = false; type = 'image/jpeg'; return tryQ(0, canvas); } // سفاري: مفيش WebP
        if (type === 'image/webp') webpOk = true;
        if (b.size <= TARGET || (i === qs.length - 1 && b.size <= HARD)) return { blob: b, w: canvas.width, h: canvas.height };
        if (i < qs.length - 1) return tryQ(i + 1, canvas);
        var c2 = document.createElement('canvas'); // لسه كبيرة: صغّر المقاس
        c2.width = Math.round(canvas.width * 0.8); c2.height = Math.round(canvas.height * 0.8);
        c2.getContext('2d').drawImage(canvas, 0, 0, c2.width, c2.height);
        return tryQ(2, c2);
      });
    }
    return tryQ(0, c);
  }

  /** صورة من الكاميرا المفتوحة. */
  function capture(video) {
    if (!video.videoWidth) return Promise.reject(new Error('الكاميرا لسه بتفتح'));
    var c = canvasFor(video.videoWidth, video.videoHeight);
    c.getContext('2d').drawImage(video, 0, 0, c.width, c.height);
    return encode(c);
  }
  /** صورة من ملف (اختيار من الصور). */
  function fromFile(file) {
    var url = URL.createObjectURL(file);
    return new Promise(function (res, rej) {
      var img = new Image();
      img.onload = function () { res(img); };
      img.onerror = function () { rej(new Error('الملف ده مش صورة أو المتصفح مش قادر يقراه')); };
      img.src = url;
    }).then(function (img) {
      var c = canvasFor(img.naturalWidth, img.naturalHeight);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      return encode(c);
    }, function (e) { URL.revokeObjectURL(url); throw e; });
  }

  root.WTCamera = { supported: supported, start: start, stop: stop, active: active, capture: capture, fromFile: fromFile };
})(typeof self !== 'undefined' ? self : this);
