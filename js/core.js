/* أداة الجرد — المنطق الأساسي (من غير واجهة)
 * الباركود الداخلي، فحص الأصناف، بناء صفوف ملف الاستيراد، وتسمية الصور.
 * القواعد هنا متطابقة مع كود الاستيراد في السيستم v2.6 (Import.gs و Barcodes.gs).
 */
(function (root) {
  'use strict';

  /* ---------- ثوابت ---------- */

  // عناوين ملف «الأصناف بكل بياناتها والرصيد الافتتاحي» في السيستم v2.6، بالحرف وبالترتيب.
  var HEADERS = [
    'اسم الصنف', 'التصنيف', 'الكود', 'التصنيف الفرعي (لون/مقاس)', 'لون التصنيف الفرعي (#RRGGBB)',
    'الباركود', 'الوحدة الأساسية', 'وحدات إضافية', 'وحدة البيع الافتراضية', 'وحدة الشراء الافتراضية',
    'سعر التكلفة', 'سعر القطاعي', 'سعر الجملة', 'حد الطلب', 'الوصف', 'يباع بالجملة', 'يظهر في المعرض',
    'روابط الصور', 'المورد', 'كود الصنف عند المورد', 'المخزن', 'الرصيد الافتتاحي', 'وحدة الرصيد'
  ];

  // الباركود الداخلي: EAN-13 = البادئة (رقمين) + كود الجهاز (رقمين) + عداد (8 أرقام) + رقم التحقق.
  // السيستم بيرفض أي باركود 13 رقم يبدأ بـ 2 (محجوز لباركوداته هو)، والبادئة اللي تبدأ بـ 0
  // بتتقري على أجهزة كتير كـ UPC-A من 12 رقم. علشان كده البادئة 99.
  var BARCODE_PREFIX = '99';
  var COUNTER_DIGITS = 8;
  var COUNTER_MAX = 99999999;

  var LIMITS = {
    nameMax: 120,          // اسم الصنف
    variantNameMax: 60,    // اسم اللون/المقاس
    variantsMax: 60,       // ألوان/مقاسات للصنف
    supCodeMax: 60,        // كود الصنف عند المورد
    photosMax: 12,         // صور الصنف (السيستم بيربط الصور بالصنف كله)
    photoBytesMax: 1024 * 1024 - 1, // أقل من 1 ميجا
    rowsPerFile: 2000,     // أقصى صفوف في ملف الاستيراد الواحد
    photosPerFolder: 500   // أقصى صور في الرفع الواحد
  };

  var YES = 'نعم', NO = 'لا';

  // الحقول الإجبارية في شاشة الصنف (مكان واحد: شيل أو ضيف هنا بس).
  // name الاسم، category التصنيف، unit الوحدة الأساسية، retail سعر البيع، cost التكلفة، qty الكمية
  var REQUIRED = { name: true, category: true, unit: true, retail: true, cost: true, qty: true };
  function isReq(k) { return !!REQUIRED[k]; }

  /** الوحدات الإضافية مكتوبة "كرتونة، دستة" → لستة أسماء. */
  /** اسم الوحدة الإضافية زي ما السيستم بيسميها: «كرتونة 24 قطعة». */
  function unitName(kind, factor, base) { return [str(kind), String(num(factor) || ''), str(base)].filter(Boolean).join(' '); }
  /** وحدات الصنف: [{ name, factor }] (الأساسية الأول). */
  function itemUnits(item) {
    var b = str(item && item.unit), out = b ? [{ name: b, factor: 1, base: true }] : [];
    ((item && item.extra) || []).forEach(function (u) { var f = num(u.factor); if (str(u.kind) && f >= 2) out.push({ name: unitName(u.kind, f, b), factor: f, kind: str(u.kind) }); });
    return out;
  }
  function unitList(s) { return str(s).split(/[،,]+/).map(str).filter(Boolean); }

  /** أسعار الصنف: { "قايمة|وحدة": سعر } → [{ list, unit, price }] (السعر الفاضي بيتشال). */
  function itemPrices(item) {
    var out = [], p = (item && item.prices) || {};
    Object.keys(p).forEach(function (k) {
      var n = num(p[k]); if (n === null || isNaN(n) || n <= 0) return;
      var i = k.indexOf('|'); if (i < 0) return;
      out.push({ list: k.slice(0, i), unit: k.slice(i + 1), price: round(n, 2) });
    });
    return out;
  }

  /* ---------- أدوات ---------- */

  function str(v) { return v === undefined || v === null ? '' : String(v).trim(); }
  /** نفس مفتاح السيستم للأسماء: مسافات زيادة + حروف صغيرة. */
  function nameKey(s) { return str(s).replace(/\s+/g, ' ').toLowerCase(); }
  /** أرقام عربية/فارسية → إنجليزية. */
  function digits(s) {
    return str(s).replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
      .replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
  }
  /** '' → null ، رقم → Number ، غير كده → NaN */
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    var s = digits(v).replace(/[,،\s]/g, '').replace('٫', '.');
    if (s === '') return null;
    var n = Number(s);
    return isNaN(n) ? NaN : n;
  }
  function round(n, d) { var p = Math.pow(10, d || 2); return Math.round(n * p) / p; }
  function pad(n, len) { var s = String(n); while (s.length < len) s = '0' + s; return s; }

  /* ---------- الباركود ---------- */

  function ean13Check(body12) {
    var s = String(body12), sum = 0;
    if (!/^\d{12}$/.test(s)) throw new Error('جسم الباركود لازم يكون 12 رقم');
    for (var i = 0; i < 12; i++) sum += Number(s.charAt(i)) * (i % 2 === 0 ? 1 : 3);
    return String((10 - (sum % 10)) % 10);
  }
  function isValidEan13(code) {
    var s = str(code);
    return /^\d{13}$/.test(s) && ean13Check(s.slice(0, 12)) === s.charAt(12);
  }
  function validDeviceCode(dc) { return /^\d{2}$/.test(str(dc)); }
  /** الباركود رقم counter على الجهاز deviceCode. */
  function makeBarcode(deviceCode, counter) {
    var dc = str(deviceCode), n = Number(counter);
    if (!validDeviceCode(dc)) throw new Error('كود الجهاز لازم يكون رقمين');
    if (!isFinite(n) || n < 1 || Math.floor(n) !== n || n > COUNTER_MAX) throw new Error('عداد الباركود خلص أو غير صحيح');
    var body = BARCODE_PREFIX + dc + pad(n, COUNTER_DIGITS);
    return body + ean13Check(body);
  }
  /** نفس فحص السيستم لباركود المصنع (checkMakerCode_) علشان مانطلعش باركود هيترفض. */
  function systemAccepts(code) {
    var c = str(code);
    if (!/^[0-9A-Za-z.\-]{4,40}$/.test(c)) return false;
    if (/^\d{13}$/.test(c)) return c.charAt(0) !== '2' && isValidEan13(c);
    return true;
  }

  /* ---------- الصنف ---------- */

  function hasVariants(item) { return !!(item && item.variants && item.variants.length); }
  /** صفوف الصنف: صف لكل لون/مقاس، أو صف واحد. كل صف عليه باركوده. */
  function rowsOf(item) {
    if (hasVariants(item)) return item.variants.map(function (v) { return { variant: v, barcode: v.barcode }; });
    return [{ variant: null, barcode: item.barcode }];
  }
  /** الباركود اللي بتتسمّى بيه صور الصنف = باركود أول صف. */
  function photoBarcode(item) { return rowsOf(item)[0].barcode || ''; }

  /**
   * فحص صنف واحد قبل الحفظ أو التصدير.
   * opts: { categories:[], suppliers:[], forExport:bool, photoSizes:[bytes] }
   * بيرجّع لستة رسائل خطأ (فاضية = سليم).
   */
  function validateItem(item, opts) {
    opts = opts || {};
    var e = [], i;
    var name = str(item.name);
    if (!name) e.push('اسم الصنف مطلوب');
    else if (name.length > LIMITS.nameMax) e.push('اسم الصنف أطول من ' + LIMITS.nameMax + ' حرف');
    if (!str(item.category)) { if (isReq('category')) e.push('اختار التصنيف'); }
    else if (opts.categories && opts.categories.length && !inList(opts.categories, item.category)) e.push('التصنيف «' + item.category + '» مش في قايمة التصنيفات');

    var retail = num(item.retail), cost = num(item.cost), wholesale = num(item.wholesale), minQty = num(item.minQty);
    if (isReq('retail') && (retail === null || retail === 0)) e.push('سعر البيع مطلوب (أكبر من صفر)');
    if (isReq('cost') && (cost === null || cost === 0)) e.push('سعر التكلفة مطلوب (أكبر من صفر)');
    if (isReq('unit') && !str(item.unit)) e.push('اختار الوحدة الأساسية');
    // الوحدات زي شاشة الصنف في السيستم: الأساسية اسم من «أسماء الوحدات»، والإضافية اسم + عدد
    var kinds = opts.kinds && opts.kinds.length ? opts.kinds : null;
    if (kinds && str(item.unit) && !inList(kinds, item.unit)) e.push('الوحدة الأساسية «' + item.unit + '» مش في أسماء الوحدات في السيستم. حدّث القوايم');
    var seenU = {};
    (item.extra || []).forEach(function (u, k) {
      var label = 'الوحدة الإضافية رقم ' + (k + 1), f = num(u.factor);
      if (!str(u.kind)) e.push(label + ': اختار اسم الوحدة');
      else if (kinds && !inList(kinds, u.kind)) e.push(label + ': «' + u.kind + '» مش في أسماء الوحدات في السيستم');
      if (!(f >= 2 && f <= 100000 && Math.floor(f) === f)) e.push(label + ': اكتب فيها كام ' + (str(item.unit) || 'قطعة') + ' (رقم صحيح من 2)');
      var key = str(u.kind) + '|' + f;
      if (seenU[key]) e.push('«' + unitName(u.kind, f, item.unit) + '» متكررة');
      seenU[key] = 1;
    });
    if ((item.extra || []).length > 8) e.push('أقصى 8 وحدات إضافية للصنف');
    Object.keys(item.prices || {}).forEach(function (k) {
      var n = num(item.prices[k]);
      if (n !== null && (isNaN(n) || n < 0)) e.push('سعر «' + k.replace('|', ' / ') + '»: رقم غير صحيح');
    });
    var inv = str(item.invoice);
    if (inv.length > 40) e.push('رقم فاتورة المشتريات طويل (أقصى 40 حرف)');
    [['سعر البيع', retail], ['سعر التكلفة', cost], ['سعر الجملة', wholesale], ['حد الطلب', minQty]].forEach(function (p) {
      if (p[1] !== null && (isNaN(p[1]) || p[1] < 0)) e.push(p[0] + ': رقم غير صحيح');
    });
    if (item.sellWholesale === YES && !(wholesale > 0)) e.push('«يباع بالجملة» محتاج سعر جملة');

    var sup = str(item.supplier), code = str(item.supplierCode);
    if (opts.suppliers && opts.suppliers.length && sup && !inList(opts.suppliers, sup)) e.push('المورد «' + sup + '» مش في قايمة الموردين');
    if (inv) {
      if (!sup) e.push('اختار المورد مع رقم فاتورة المشتريات');
      if (!(cost > 0)) e.push('سعر التكلفة مطلوب مع فاتورة المشتريات');
    }
    if (code.length > LIMITS.supCodeMax) e.push('كود الصنف عند المورد طويل جدًا');

    if (hasVariants(item)) {
      if (item.variants.length > LIMITS.variantsMax) e.push('أقصى ' + LIMITS.variantsMax + ' لون/مقاس للصنف');
      var seen = {};
      item.variants.forEach(function (v, k) {
        var label = 'اللون/المقاس رقم ' + (k + 1);
        var vn = str(v.name);
        if (!vn) e.push(label + ': الاسم مطلوب');
        else if (vn.length > LIMITS.variantNameMax) e.push(label + ': الاسم طويل جدًا');
        else if (seen[nameKey(vn)]) e.push('«' + vn + '» متكرر في ألوان/مقاسات الصنف');
        seen[nameKey(vn)] = 1;
        if (str(v.color) && !/^#?[0-9A-Fa-f]{6}$/.test(str(v.color))) e.push(label + ': اللون لازم يكون بالشكل #RRGGBB');
        var q = num(v.qty);
        if (q !== null && (isNaN(q) || q < 0)) e.push(label + ': الكمية غير صحيحة');
        if (str(v.supplierCode).length > LIMITS.supCodeMax) e.push(label + ': كود المورد طويل جدًا');
        if (str(v.supplierCode) && !sup) e.push(label + ': كود المورد محتاج اختيار المورد');
      });
      if (sup && !inv && !code && !item.variants.some(function (v) { return str(v.supplierCode); })) e.push('المورد محتاج كود الصنف عنده أو رقم فاتورة مشتريات');
      var tq = 0; item.variants.forEach(function (v) { var x = num(v.qty); if (x > 0) tq += x; });
      if ((isReq('qty') || inv) && !(tq > 0)) e.push('اكتب الكمية لكل لون/مقاس');
    } else {
      var q0 = num(item.qty);
      if (q0 !== null && (isNaN(q0) || q0 < 0)) e.push('الكمية غير صحيحة');
      if (str(item.qtyUnit) && !(q0 > 0)) e.push('«وحدة الكمية» من غير كمية');
      if ((isReq('qty') || inv) && !(q0 > 0)) e.push('الكمية مطلوبة (أكبر من صفر)');
    }
    if (code && !sup) e.push('اختار المورد مع كود الصنف عنده (السيستم بيسجّلهم مع بعض)');
    if (sup && !inv && !code && !hasVariants(item)) e.push('المورد محتاج كود الصنف عنده أو رقم فاتورة مشتريات');

    var photos = item.photoIds || [];
    if (photos.length > LIMITS.photosMax) e.push('أقصى ' + LIMITS.photosMax + ' صورة للصنف');
    if (opts.photoSizes) opts.photoSizes.forEach(function (b, k) { if (b > LIMITS.photoBytesMax) e.push('الصورة رقم ' + (k + 1) + ' أكبر من 1 ميجا'); });

    if (opts.forExport) {
      var rows = rowsOf(item);
      for (i = 0; i < rows.length; i++) {
        if (!rows[i].barcode) e.push('الصنف من غير باركود (افتحه واحفظه تاني)');
        else if (!systemAccepts(rows[i].barcode)) e.push('الباركود ' + rows[i].barcode + ' مش هيتقبل في السيستم');
      }
    }
    return dedupe(e);
  }
  function inList(list, v) { var k = nameKey(v); return list.some(function (x) { return nameKey(x) === k; }); }
  function dedupe(a) { var o = [], s = {}; a.forEach(function (x) { if (!s[x]) { s[x] = 1; o.push(x); } }); return o; }

  /**
   * فحص مجموعة أصناف هتطلع في ملف واحد: الأخطاء لكل صنف + التكرار بين الأصناف.
   * بيرجّع [{ item, errors: [] }] للأصناف اللي فيها مشاكل بس.
   */
  function validateBatch(items, opts) {
    opts = opts || {};
    var out = [], byName = {}, byBc = {};
    items.forEach(function (it) {
      var errs = validateItem(it, { categories: opts.categories, suppliers: opts.suppliers, forExport: true,
        photoSizes: opts.photoSizesOf ? opts.photoSizesOf(it) : null });
      var nk = nameKey(it.name);
      if (nk) { if (byName[nk]) errs.push('نفس الاسم موجود في صنف تاني في الجردة: «' + byName[nk].name + '». غيّر الاسم أو خليه لون/مقاس من نفس الصنف'); else byName[nk] = it; }
      var own = {};
      rowsOf(it).forEach(function (r) {
        if (!r.barcode) return;
        if (own[r.barcode]) errs.push('الباركود ' + r.barcode + ' متكرر جوه نفس الصنف');
        else if (byBc[r.barcode]) errs.push('الباركود ' + r.barcode + ' متكرر مع «' + byBc[r.barcode].name + '»');
        own[r.barcode] = 1;
      });
      Object.keys(own).forEach(function (b) { if (!byBc[b]) byBc[b] = it; });
      if (errs.length) out.push({ item: it, errors: dedupe(errs) });
    });
    return out;
  }

  /* ---------- ملف الاستيراد ---------- */

  function numOut(v) { var n = num(v); return n === null || isNaN(n) ? '' : round(n, 4); }
  function qtyOut(v) { var n = num(v); return n === null || isNaN(n) || n <= 0 ? '' : round(n, 4); }
  function colorOut(c) { var s = str(c).replace('#', '').toUpperCase(); return s ? '#' + s : ''; }

  /** صفوف صنف واحد في ملف الاستيراد (من غير صف العناوين). */
  function itemRows(item, storeName) {
    var rows = [], vs = hasVariants(item), sup = str(item.supplier);
    rowsOf(item).forEach(function (r, i) {
      var v = r.variant, first = i === 0, row = new Array(HEADERS.length);
      for (var k = 0; k < row.length; k++) row[k] = '';
      // بيانات الصنف العامة: أول صف بس
      if (first) {
        row[0] = str(item.name);
        row[1] = str(item.category);
        row[6] = str(item.unit);
        row[7] = str(item.units);
        row[8] = str(item.defSale);
        row[9] = str(item.defPurchase);
        row[10] = numOut(item.cost);
        row[11] = numOut(item.retail);
        row[12] = numOut(item.wholesale);
        row[13] = numOut(item.minQty);
        row[14] = str(item.description);
        row[15] = item.sellWholesale === YES || item.sellWholesale === NO ? item.sellWholesale : '';
        row[16] = item.gallery === YES || item.gallery === NO ? item.gallery : '';
      } else {
        row[0] = str(item.name); // نفس اسم الصنف بالظبط في كل صفوف الألوان/المقاسات
      }
      // أعمدة كل صف
      if (vs) { row[3] = str(v.name); row[4] = colorOut(v.color); }
      row[5] = str(r.barcode);
      var code = vs ? (str(v.supplierCode) || (first ? str(item.supplierCode) : '')) : str(item.supplierCode);
      if (sup && code) { row[18] = sup; row[19] = code; }
      var q = vs ? qtyOut(v.qty) : qtyOut(item.qty);
      row[20] = str(storeName);
      row[21] = q;
      row[22] = q === '' ? '' : str(item.qtyUnit);
      rows.push(row);
    });
    return rows;
  }

  /** الأصناف → ملفات (كل ملف ≤ 2000 صف، والصنف مايتقسمش على ملفين). */
  function buildFiles(items, storeName) {
    var files = [], cur = [];
    items.forEach(function (it) {
      var r = itemRows(it, storeName);
      if (cur.length && cur.length + r.length > LIMITS.rowsPerFile) { files.push(cur); cur = []; }
      cur = cur.concat(r);
    });
    if (cur.length || !files.length) files.push(cur);
    return files.map(function (rows) { return [HEADERS.slice()].concat(rows); });
  }

  /* ---------- الصور ---------- */

  function extOf(type) { return /webp/.test(type || '') ? 'webp' : /png/.test(type || '') ? 'png' : 'jpg'; }
  /**
   * أسماء صور صنف: الأولى = الباركود، والباقي _02 … _12.
   * الرقمين (02 بدل 2) علشان ترتيب الملفات بالاسم يفضل صح (_10 تيجي بعد _09).
   * السيستم بيقبل أي رقم من 1 أو 2 خانة بعد _ .
   */
  function photoNames(item, types) {
    var bc = photoBarcode(item);
    return (types || []).map(function (t, i) { return bc + (i === 0 ? '' : '_' + pad(i + 1, 2)) + '.' + extOf(t); });
  }
  /** توزيع صور الأصناف على فولدرات ≤ 500 صورة، وصور الصنف الواحد في نفس الفولدر. */
  function photoFolders(groups) { // groups: [[name,...] لكل صنف]
    var folders = [], cur = [];
    groups.forEach(function (g) {
      if (!g.length) return;
      if (cur.length && cur.length + g.length > LIMITS.photosPerFolder) { folders.push(cur); cur = []; }
      cur = cur.concat(g);
    });
    if (cur.length) folders.push(cur);
    return folders;
  }

  /* ---------- أسماء الملفات ---------- */

  function stamp(d) {
    d = d || new Date();
    return d.getFullYear() + pad(d.getMonth() + 1, 2) + pad(d.getDate(), 2) + '_' + pad(d.getHours(), 2) + pad(d.getMinutes(), 2);
  }
  function safeName(s) { return str(s).replace(/[\\\/:*?"<>|\u0000-\u001F]+/g, ' ').replace(/\s+/g, '_').replace(/^_+|_+$/g, '').slice(0, 60) || 'مخزن'; }
  function countZipName(storeName, d) { return 'جردة_' + safeName(storeName) + '_' + stamp(d) + '.zip'; }
  function itemsFileName(d, part, parts) { return 'اصناف_المخزن_' + stamp(d) + (parts > 1 ? '_' + part : '') + '.xlsx'; }
  function photoFolderName(i) { return 'صور_' + (i + 1); }

  /** UUID v4 (العميل). */
  function uuid() {
    var c = root.crypto || (typeof require === 'function' ? require('crypto').webcrypto : null);
    if (c && c.randomUUID) return c.randomUUID();
    var b = new Uint8Array(16); c.getRandomValues(b);
    b[6] = (b[6] & 15) | 64; b[8] = (b[8] & 63) | 128;
    var h = Array.prototype.map.call(b, function (x) { return (x + 256).toString(16).slice(1); }).join('');
    return h.slice(0, 8) + '-' + h.slice(8, 12) + '-' + h.slice(12, 16) + '-' + h.slice(16, 20) + '-' + h.slice(20);
  }

  var api = {
    HEADERS: HEADERS, LIMITS: LIMITS, REQUIRED: REQUIRED, isReq: isReq, unitList: unitList, unitName: unitName, itemUnits: itemUnits, itemPrices: itemPrices, BARCODE_PREFIX: BARCODE_PREFIX, COUNTER_MAX: COUNTER_MAX, YES: YES, NO: NO,
    str: str, nameKey: nameKey, num: num, digits: digits, pad: pad,
    ean13Check: ean13Check, isValidEan13: isValidEan13, validDeviceCode: validDeviceCode, makeBarcode: makeBarcode, systemAccepts: systemAccepts,
    hasVariants: hasVariants, rowsOf: rowsOf, photoBarcode: photoBarcode, validateItem: validateItem, validateBatch: validateBatch,
    itemRows: itemRows, buildFiles: buildFiles, photoNames: photoNames, photoFolders: photoFolders, extOf: extOf,
    stamp: stamp, safeName: safeName, countZipName: countZipName, itemsFileName: itemsFileName, photoFolderName: photoFolderName, uuid: uuid
  };
  root.WTCore = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : this);
