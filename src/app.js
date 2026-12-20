/* منصة قوالب الإعلانات المعتمدة — جامعة الأميرة نورة بنت عبدالرحمن
 * All positions/sizes below are taken from the approved PowerPoint templates
 * (قوالب الدعوة والاعلان والورش.pptx — 1270×808 pt, and قالب تهنئة — 595×842 pt).
 * One CSS pixel on the stage = one point of the original template. */
(function () {
  "use strict";

  var A = {
    logo: { pnu: "assets/logo-pnu.png", deanship: "assets/logo-deanship.png" },
    logoTight: { pnu: "assets/logo-pnu-tight.png", deanship: "assets/logo-deanship-tight.png" },
    footer: "assets/footer.png",
    ribbonAnnounce: "assets/ribbon-announce.png",
    ribbonInvite: "assets/ribbon-invite.png",
    greetingBg: "assets/greeting-bg.jpg",
    greetingBadge: "assets/greeting-badge.png",
    i: {
      wDate: "assets/icons/w-date.png", wLoc: "assets/icons/w-loc.png", wTime: "assets/icons/w-time.png",
      wFee: "assets/icons/w-fee.png", wSeats: "assets/icons/w-seats.png",
      bDate: "assets/icons/b-date.png", bTime: "assets/icons/b-time.png", bLoc: "assets/icons/b-loc.png",
      mail: "assets/icons/mail.png"
    }
  };

  var BAR_COLORS = ["#00D273", "#02747F", "#4BA586", "#8984CA", "#00A8CF", "#3EBA77"];

  /* ---------- field definitions ---------- */
  var F = {
    intro: { label: "العبارة الافتتاحية", type: "text" },
    title: { label: "العنوان", type: "text" },
    presenter: { label: "المقدم / المحاور", type: "text", hint: "مثال: المدربة: د. نورة العتيبي" },
    presenterInfo: { label: "معلومة عن المقدم (اختياري)", type: "text" },
    axesTitle: { label: "عنوان المحاور", type: "text" },
    axes: { label: "المحاور (كل محور في سطر)", type: "textarea" },
    date: { label: "التاريخ", type: "date", hint: "يُكتب تلقائياً بالهجري والميلادي" },
    dateText: { label: "نص التاريخ يدوياً (اختياري)", type: "text", hint: "يُستخدم بدلاً من التاريخ التلقائي" },
    time: { label: "الوقت", type: "timerange" },
    location: { label: "الموقع", type: "text" },
    fees: { label: "الرسوم (اختياري)", type: "text" },
    seats: { label: "عدد المقاعد (اختياري)", type: "text" },
    note: { label: "ملاحظة لا تتجاوز السطر (اختياري)", type: "text" },
    invite: { label: "عبارة الدعوة", type: "textarea" },
    eventName: { label: "اسم الفعالية", type: "text" },
    description: { label: "وصف الفعالية (اختياري)", type: "textarea" },
    body: { label: "نص الإعلان", type: "textarea" },
    contact: { label: "للتواصل والاستفسار (بريد أو رقم)", type: "text" },
    entity: { label: "سطر التهنئة", type: "text" },
    message: { label: "نص التهنئة", type: "textarea", hint: "ضعي الكلمة بين نجمتين *هكذا* لتظهر باللون الأخضر المضيء" },
    sectionTitle: { label: "العنوان الختامي", type: "text" },
    names: { label: "الأسماء (اختياري، اسم في كل سطر)", type: "textarea" },
    account: { label: "حساب الجهة", type: "text" },
    period: { label: "الفترة / التاريخ (اختياري)", type: "text" },
    summary: { label: "ملخص التقرير (اختياري)", type: "textarea" },
    chartTitle: { label: "عنوان الرسم البياني", type: "text" },
    chartType: { label: "شكل الإحصائيات", type: "select", options: [["bars", "رسم بياني بالأعمدة"], ["donuts", "نسب دائرية (للأرقام من 100)"]] },
    stats: { label: "الإحصائيات (حتى 6)", type: "stats", hint: "يمكن إضافة رمز بعد الرقم مثل % أو +" }
  };

  /* ---------- announcement types ---------- */
  var TYPES = [
    {
      id: "workshop", label: "ورشة عمل", sub: "قالب ورشة", tpl: "workshop",
      fields: ["intro", "title", "presenter", "presenterInfo", "axesTitle", "axes", "date", "dateText", "time", "location", "fees", "seats", "note"],
      d: {
        intro: "تقيم عمادة البحث العلمي والمكتبات ورشة عمل بعنوان",
        title: "مهارات البحث في قواعد المعلومات العالمية",
        presenter: "المدربة: د. اسم المدربة",
        presenterInfo: "أستاذ مشارك",
        axesTitle: "محاور الورشة :",
        axes: "التعريف بقواعد المعلومات المشتركة بالمكتبة\nاستراتيجيات البحث المتقدم\nإدارة المراجع والاستشهادات",
        date: "", dateText: "", timeFrom: "10:00", timeTo: "12:00",
        location: "المكتبة المركزية - قاعة التدريب",
        fees: "مجاناً", seats: "30 مقعداً",
        note: "يرجى إبراز البطاقة الجامعية عند الحضور"
      }
    },
    {
      id: "dialogue", label: "جلسة حوارية", sub: "قالب ورشة", tpl: "workshop",
      fields: ["intro", "title", "presenter", "presenterInfo", "axesTitle", "axes", "date", "dateText", "time", "location", "fees", "seats", "note"],
      d: {
        intro: "تنظم عمادة البحث العلمي والمكتبات جلسة حوارية بعنوان",
        title: "مستقبل النشر العلمي في عصر الذكاء الاصطناعي",
        presenter: "تحاورها: أ. اسم المحاورة",
        presenterInfo: "",
        axesTitle: "محاور الجلسة :",
        axes: "واقع النشر العلمي اليوم\nأدوات الذكاء الاصطناعي في البحث\nأخلاقيات النشر والنزاهة العلمية",
        date: "", dateText: "", timeFrom: "11:00", timeTo: "12:30",
        location: "المكتبة المركزية - القاعة الكبرى",
        fees: "", seats: "",
        note: ""
      }
    },
    {
      id: "event", label: "فعالية", sub: "قالب دعوة", tpl: "invite",
      fields: ["invite", "eventName", "description", "date", "dateText", "time", "location", "note"],
      d: {
        invite: "يسر عمادة البحث العلمي والمكتبات دعوتكم لحضور",
        eventName: "اسم الفعالية",
        description: "وصف مختصر للفعالية إن وجد",
        date: "", dateText: "", timeFrom: "09:00", timeTo: "12:00",
        location: "المكتبة المركزية",
        note: ""
      }
    },
    {
      id: "announce", label: "إعلان عام", sub: "قالب إعلان", tpl: "announce",
      fields: ["title", "body", "contact", "note"],
      d: {
        title: "عنوان الإعلان",
        body: "هذا النص مثال يمكن أن يستبدل في نفس المساحة، ويكتب فيه نص الإعلان بشكل مختصر وواضح.",
        contact: "email@pnu.edu.sa",
        note: ""
      }
    },
    {
      id: "national", label: "اليوم الوطني", sub: "قالب تهنئة", tpl: "greeting",
      fields: ["entity", "message", "sectionTitle", "names", "account"],
      d: {
        entity: "تهنئ عمادة البحث العلمي والمكتبات",
        message: "القيادة الرشيدة والشعب السعودي الكريم\nبمناسبة *اليوم الوطني السعودي 96*",
        sectionTitle: "دام عزّك يا وطن",
        names: "",
        account: "_pnu_ksa"
      }
    },
    {
      id: "report", label: "تقرير وإحصائيات", sub: "قالب تقرير", tpl: "report",
      fields: ["title", "period", "summary", "stats", "chartType", "chartTitle", "note"],
      d: {
        title: "التقرير الربعي لعمادة البحث العلمي والمكتبات",
        period: "الربع الأول 2026",
        summary: "ملخص مختصر لأبرز منجزات الفترة ومؤشرات الأداء.",
        chartType: "bars",
        chartTitle: "مؤشرات الأداء",
        stats: [
          { l: "الورش التدريبية", v: "24" },
          { l: "المستفيدات", v: "1250" },
          { l: "الساعات التدريبية", v: "96" },
          { l: "نسبة الرضا", v: "92%" }
        ],
        note: ""
      }
    },
    {
      id: "eid", label: "الأعياد", sub: "قالب تهنئة", tpl: "greeting",
      fields: ["entity", "message", "sectionTitle", "names", "account"],
      d: {
        entity: "تهنئ عمادة البحث العلمي والمكتبات",
        message: "منسوبات الجامعة وطالباتها\nبمناسبة *عيد الفطر المبارك*\nأعاده الله علينا وعليكم بالخير واليمن والبركات",
        sectionTitle: "كل عام وأنتم بخير",
        names: "",
        account: "_pnu_ksa"
      }
    }
  ];

  /* ---------- state ---------- */
  var STORE_KEY = "pnu-announcements-v1";
  var saved = {};
  try { saved = JSON.parse(localStorage.getItem(STORE_KEY) || "{}") || {}; } catch (e) { saved = {}; }

  var state = {
    type: saved.type && byId(saved.type) ? saved.type : "workshop",
    data: {},
    mainLogo: saved.mainLogo === "pnu" ? "pnu" : "deanship",
    barColor: BAR_COLORS.indexOf(saved.barColor) >= 0 ? saved.barColor : BAR_COLORS[0],
    customLogo: null, extraLogo: null, qrImage: null, graphic: null,
    qrLink: saved.qrLink || ""
  };
  TYPES.forEach(function (t) {
    state.data[t.id] = Object.assign(JSON.parse(JSON.stringify(t.d)), (saved.data && saved.data[t.id]) || {});
  });

  function byId(id) { for (var i = 0; i < TYPES.length; i++) if (TYPES[i].id === id) return TYPES[i]; return null; }
  function cur() { return byId(state.type); }
  function persist() {
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify({
        type: state.type, data: state.data, mainLogo: state.mainLogo === "custom" ? "deanship" : state.mainLogo,
        barColor: state.barColor, qrLink: state.qrLink
      }));
    } catch (e) { /* storage full or disabled */ }
  }

  /* ---------- helpers ---------- */
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function hl(s) { return esc(s).replace(/\*([^*]+)\*/g, '<span class="hl">$1</span>'); }
  function box(x, y, w, h) { return "left:" + x + "px;top:" + y + "px;width:" + w + "px;height:" + h + "px;"; }
  function lines(s) { return String(s || "").split(/\n+/).map(function (l) { return l.trim(); }).filter(Boolean); }

  function fmtTime(t) {
    if (!t) return "";
    var p = t.split(":"), h = +p[0], m = p[1];
    var suf = h < 12 ? "صباحاً" : "مساءً";
    var h12 = h % 12 === 0 ? 12 : h % 12;
    return h12 + ":" + m + " " + suf;
  }
  function timeText(d) {
    if (d.timeFrom && d.timeTo) return "من " + fmtTime(d.timeFrom) + "\nإلى " + fmtTime(d.timeTo);
    if (d.timeFrom) return "الساعة " + fmtTime(d.timeFrom);
    return "";
  }
  function dateText(d, oneLine) {
    if (d.dateText && d.dateText.trim()) return d.dateText.trim();
    if (!d.date) return "";
    var p = d.date.split("-"), dt = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], 12));
    var hij = "", greg = "", wd = "";
    try {
      wd = new Intl.DateTimeFormat("ar-SA", { weekday: "long", timeZone: "UTC" }).format(dt);
      hij = new Intl.DateTimeFormat("ar-SA-u-ca-islamic-umalqura-nu-latn", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" })
        .format(dt).replace(/\s*هـ$/, "") + "هـ";
      greg = new Intl.DateTimeFormat("ar-u-ca-gregory-nu-latn", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" }).format(dt) + "م";
    } catch (e) { return d.date; }
    return wd + " " + hij + (oneLine ? " الموافق " : "\nالموافق ") + greg;
  }

  function logoSrc(tight) {
    if (state.mainLogo === "custom" && state.customLogo) return state.customLogo;
    return (tight ? A.logoTight : A.logo)[state.mainLogo === "pnu" ? "pnu" : "deanship"];
  }

  function qrMarkup() {
    if (state.qrImage) return '<img src="' + state.qrImage + '" alt="">';
    var link = (state.qrLink || "").trim();
    if (!link || typeof qrcode !== "function") return "";
    try {
      var q = qrcode(0, "M");
      q.addData(unescape(encodeURIComponent(link)), "Byte");
      q.make();
      return q.createSvgTag({ cellSize: 4, margin: 0, scalable: true });
    } catch (e) { return ""; }
  }

  /* shared landscape chrome: main logo, extra logo, coloured bar + footer */
  function chrome() {
    var h = '<div class="el img" style="' + box(964, -9, 303, 186) + '"><img class="contain" src="' + logoSrc() + '" alt=""></div>';
    if (state.extraLogo) {
      h += '<div class="el img" style="' + box(634, 46, 257, 81) + '"><img class="contain" style="object-position:right center" src="' + state.extraLogo + '" alt=""></div>';
    }
    h += '<div class="el" style="' + box(39, 725, 199, 10) + "background:" + state.barColor + '"></div>';
    h += '<div class="el img" style="' + box(39, 735, 463, 41) + '"><img src="' + A.footer + '" alt=""></div>';
    return h;
  }
  function qrBlock(x, y, w, h, cap) {
    var q = qrMarkup();
    if (!q) return "";
    var out = '<div class="el qr" style="' + box(x, y, w, h) + '">' + q + "</div>";
    if (cap) out += '<div class="el qr-cap" style="' + box(x - 10, y + h + 4, w + 20, 18) + '">' + esc(cap) + "</div>";
    return out;
  }

  /* ---------- templates ---------- */
  var TPL = {};

  /* قالب ورشة 1 */
  TPL.workshop = {
    w: 1270, h: 808,
    render: function (d) {
      var h = chrome();
      h += qrBlock(39, 36, 99, 91, "للتسجيل");
      h += '<p class="el t r w4" data-fit="24" style="' + box(39, 206, 1187, 50) + 'font-size:24px">' + esc(d.intro) + "</p>";
      h += '<div class="el vcenter" style="' + box(634, 257, 592, 60) + 'background:#02747F;padding:0 16px">' +
        '<p class="t r w5" data-fit="32" style="color:#fff;font-size:32px;max-height:60px;line-height:1.2">' + esc(d.title) + "</p></div>";
      if (d.presenter || d.presenterInfo) {
        h += '<div class="el" style="' + box(689, 319, 537, 77) + 'background:#4BA586;display:flex;align-items:center;gap:14px;padding:0 16px">' +
          '<p class="t r w4" data-fit="28" style="flex:1;color:#fff;font-size:28px;max-height:77px;line-height:1.25">' + esc(d.presenter) + "</p>" +
          (d.presenterInfo ? '<p class="t r w3" data-fit="18" style="width:149px;max-height:60px;color:#fff;font-size:18px;line-height:1.2">' + esc(d.presenterInfo) + "</p>" : "") +
          "</div>";
      }
      var ax = lines(d.axes);
      if (d.axesTitle || ax.length) {
        h += '<p class="el t r w5" style="' + box(826, 411, 400, 49) + 'font-size:32px;color:#4BA586;white-space:nowrap">' + esc(d.axesTitle) + "</p>";
        h += '<ul class="el bullets t r w4" data-fit="24" style="' + box(454, 470, 772, 230) + 'font-size:24px;line-height:1.45">' +
          ax.map(function (a) { return "<li>" + esc(a) + "</li>"; }).join("") + "</ul>";
      }
      var rows = [
        [A.i.wDate, dateText(d)], [A.i.wLoc, d.location], [A.i.wTime, timeText(d).replace("\n", " ")],
        [A.i.wFee, d.fees], [A.i.wSeats, d.seats]
      ];
      var y0 = [425, 479, 533, 588, 643];
      rows.forEach(function (r, i) {
        if (!r[1]) return;
        h += '<div class="el img" style="' + box(362, y0[i], 26, 27) + '"><img class="contain" src="' + r[0] + '" alt=""></div>';
        h += '<p class="el t r w3 vcenter" data-fit="21" style="' + box(39, y0[i] - 10, 313, 47) + 'font-size:21px;line-height:1.15">' + esc(r[1]) + "</p>";
      });
      if (d.note) h += '<p class="el t r w3" data-fit="24" style="' + box(634, 736, 592, 46) + 'font-size:24px;color:#4BA586;white-space:nowrap">' + esc(d.note) + "</p>";
      return h;
    }
  };

  /* قالب دعوة */
  TPL.invite = {
    w: 1270, h: 808,
    render: function (d) {
      var h = chrome();
      h += '<div class="el img" style="' + box(39, 0, 101, 280) + '"><img src="' + A.ribbonInvite + '" alt=""></div>';
      h += '<div class="el vcenter" style="' + box(189, 215, 965, 165) + '"><p class="t c w4" data-fit="32" style="font-size:32px;max-height:165px">' + esc(d.invite) + "</p></div>";
      h += '<div class="el vcenter" style="' + box(160, 395, 1020, 90) + '"><p class="t c w7" data-fit="60" style="font-size:60px;color:#00A8CF;line-height:1.2;max-height:90px">' + esc(d.eventName) + "</p></div>";
      if (d.description) h += '<p class="el t c w4" data-fit="32" style="' + box(189, 500, 965, 95) + 'font-size:32px">' + esc(d.description) + "</p>";
      var cells = [
        [977, 793, A.i.bDate, dateText(d)], [757, 574, A.i.bTime, timeText(d)], [509, 328, A.i.bLoc, d.location]
      ];
      [967, 747, 500].forEach(function (x) { h += '<div class="vsep" style="left:' + x + "px;top:616px;height:54px\"></div>"; });
      cells.forEach(function (c) {
        if (!c[3]) return;
        h += '<div class="el img" style="' + box(c[0], 630, 26, 27) + '"><img class="contain" src="' + c[2] + '" alt=""></div>';
        h += '<div class="el vcenter" style="' + box(c[1], 606, 175, 74) + '"><p class="t r w3" data-fit="17" style="font-size:17px;line-height:1.3;max-height:74px">' + esc(c[3]) + "</p></div>";
      });
      h += qrBlock(39, 634, 85, 80, "");
      if (d.note) h += '<p class="el t r w3" data-fit="24" style="' + box(634, 736, 573, 46) + 'font-size:24px;color:#00A8CF;white-space:nowrap">' + esc(d.note) + "</p>";
      return h;
    }
  };

  /* قالب إعلان */
  TPL.announce = {
    w: 1270, h: 808,
    render: function (d) {
      var h = chrome();
      h += '<div class="el" style="' + box(39, 0, 550, 618) + 'overflow:hidden">' +
        (state.graphic ? '<img class="fill cover" src="' + state.graphic + '" alt="">'
          : '<div class="ph-hint">مساحة خاصة لإضافة صورة<br><small>ارفعي الصورة من قسم «الشعارات والباركود» — لا تظهر هذه العبارة في الملف المُصدَّر</small></div>') + "</div>";
      h += '<div class="el img" style="' + box(39, 0, 101, 280) + '"><img src="' + A.ribbonAnnounce + '" alt=""></div>';
      h += '<div class="el vcenter" style="' + box(634, 231, 573, 88) + '"><p class="t r w7" data-fit="40" style="font-size:40px;color:#007881;line-height:1.2;max-height:88px">' + esc(d.title) + "</p></div>";
      h += '<p class="el t r w4" data-fit="32" style="' + box(634, 342, 573, 290) + 'font-size:32px;line-height:1.5">' + esc(d.body) + "</p>";
      h += qrBlock(39, 634, 85, 80, "");
      if (d.contact) {
        h += '<div class="el img" style="' + box(1181, 667, 31, 23) + '"><img class="contain" src="' + A.i.mail + '" alt=""></div>';
        h += '<p class="el t r w4" style="' + box(634, 660, 538, 40) + 'font-size:20px;color:#02747F;white-space:nowrap">للتواصل والاستفسار: <span dir="ltr" class="w3">' + esc(d.contact) + "</span></p>";
      }
      if (d.note) h += '<p class="el t r w3" data-fit="24" style="' + box(634, 736, 573, 46) + 'font-size:24px;color:#8984CA;white-space:nowrap">' + esc(d.note) + "</p>";
      return h;
    }
  };

  /* قالب تقرير — chart styles taken from the approved presentation template (قالب عرض) */
  var STAT_COLORS = ["#02747F", "#4BA586", "#8984CA", "#00A8CF", "#00D273", "#8E8E8E"];
  function toNum(v) {
    var s = String(v || "").replace(/[٠-٩]/g, function (c) { return "٠١٢٣٤٥٦٧٨٩".indexOf(c); }).replace(/[,٬\s]/g, "");
    var m = s.match(/-?\d+(\.\d+)?/);
    return m ? parseFloat(m[0]) : 0;
  }
  function fmtVal(v) {
    var s = String(v || "").trim();
    return s.replace(/\d{4,}/g, function (n) { return Number(n).toLocaleString("en-US"); });
  }
  TPL.report = {
    w: 1270, h: 808,
    render: function (d) {
      var h = chrome();
      var stats = (d.stats || []).filter(function (x) { return x && (x.l || x.v); }).slice(0, 6);
      h += qrBlock(39, 36, 99, 91, "");
      h += '<div class="el vcenter" style="' + box(634, 200, 592, 66) + 'background:#02747F;padding:0 16px">' +
        '<p class="t r w5" data-fit="30" style="color:#fff;font-size:30px;max-height:66px;line-height:1.2">' + esc(d.title) + "</p></div>";
      if (d.period) h += '<div class="el vcenter" style="' + box(780, 268, 446, 44) + 'background:#4BA586;padding:0 16px">' +
        '<p class="t r w4" data-fit="22" style="color:#fff;font-size:22px;white-space:nowrap">' + esc(d.period) + "</p></div>";
      var top = 330;
      if (d.summary) {
        h += '<p class="el t r w4" data-fit="22" style="' + box(634, 330, 592, 92) + 'font-size:22px;line-height:1.45">' + esc(d.summary) + "</p>";
        top = 440;
      }
      /* KPI cards */
      if (stats.length) {
        var cols = stats.length <= 2 ? stats.length : (stats.length === 4 ? 2 : 3);
        var rows = Math.ceil(stats.length / cols), gap = 14;
        var areaH = 700 - top, cw = (592 - gap * (cols - 1)) / cols, ch = Math.min(130, (areaH - gap * (rows - 1)) / rows);
        stats.forEach(function (st, i) {
          var c = i % cols, r = Math.floor(i / cols), col = STAT_COLORS[i % STAT_COLORS.length];
          var x = 1226 - (c + 1) * cw - c * gap, y = top + r * (ch + gap);
          h += '<div class="el kpi" style="' + box(Math.round(x), Math.round(y), Math.round(cw), Math.round(ch)) + "border-top-color:" + col + '">' +
            '<p class="w7 kpi-v" style="color:' + col + ";font-size:" + Math.round(Math.min(cols === 3 ? 42 : 50, (cw - 32) / Math.max(1, fmtVal(st.v).length) * 1.7, ch * 0.42)) + 'px" dir="auto">' + esc(fmtVal(st.v)) + "</p>" +
            '<p class="w4 kpi-l t" style="font-size:18px">' + esc(st.l) + "</p></div>";
        });
      }
      /* chart panel */
      h += '<div class="el chart-panel" style="' + box(39, 190, 560, 510) + '">';
      if (d.chartTitle) h += '<p class="w5 chart-title">' + esc(d.chartTitle) + "</p>";
      if (stats.length) {
        if (d.chartType === "donuts") {
          h += '<div class="donuts n' + stats.length + '">' + stats.map(function (st, i) {
            var p = Math.max(0, Math.min(100, toNum(st.v))), col = STAT_COLORS[i % STAT_COLORS.length];
            return '<div class="donut-cell"><div class="donut" style="background:conic-gradient(' + col + " 0 " + p + "%, #EDEDED " + p + '% 100%)">' +
              '<div class="donut-hole w7">' + esc(Math.round(p * 10) / 10 + "%") + "</div></div>" +
              '<p class="w4 donut-l">' + esc(st.l) + "</p></div>";
          }).join("") + "</div>";
        } else {
          var max = Math.max.apply(null, stats.map(function (st) { return toNum(st.v); }).concat([1]));
          h += '<div class="bars">' + stats.map(function (st, i) {
            var pct = Math.max(2, toNum(st.v) / max * 100), col = STAT_COLORS[i % STAT_COLORS.length];
            return '<div class="bar-col"><p class="w5 bar-v" style="color:' + col + '">' + esc(fmtVal(st.v)) + "</p>" +
              '<div class="bar-track"><div class="bar" style="height:' + pct + "%;background:" + col + '"></div></div>' +
              '<p class="w4 bar-l">' + esc(st.l) + "</p></div>";
          }).join("") + "</div>";
        }
      }
      h += "</div>";
      if (d.note) h += '<p class="el t r w3" data-fit="24" style="' + box(634, 736, 592, 46) + 'font-size:24px;color:#4BA586;white-space:nowrap">' + esc(d.note) + "</p>";
      return h;
    }
  };

  /* قالب تهنئة (A4 عمودي) */
  TPL.greeting = {
    w: 595, h: 842,
    render: function (d) {
      var h = '<div class="el img" style="' + box(0, 0, 595, 842) + '"><img src="' + A.greetingBg + '" alt=""></div>';
      h += '<div class="el g-photo" style="' + box(72, 0, 450, 256) + '">' +
        (state.graphic ? '<img class="fill cover" src="' + state.graphic + '" alt="">'
          : '<div class="ph-hint" style="font-size:20px;padding:20px 20px 50px">مساحة خاصة لإضافة صورة<br><small style="font-size:13px">لا تظهر هذه العبارة في الملف المُصدَّر</small></div>') + "</div>";
      h += '<div class="el img" style="' + box(156, 235, 283, 56) + '"><img src="' + A.greetingBadge + '" alt=""></div>';
      if (d.entity) h += '<div class="el g-band" style="' + box(59, 324, 476, 48) + '"><p class="t c w4" data-fit="21" style="font-size:21px;white-space:nowrap;max-width:450px">' + esc(d.entity) + "</p></div>";
      var names = lines(d.names);
      var msgH = names.length ? 120 : 170;
      h += '<div class="el vcenter" style="' + box(55, 388, 485, msgH) + '"><p class="t c w4" data-fit="22" style="font-size:22px;color:#fff;line-height:1.65;max-height:' + msgH + 'px">' + hl(d.message) + "</p></div>";
      if (names.length) {
        if (d.sectionTitle) h += '<div class="el g-sec w5" style="' + box(72, 526, 445, 32) + 'font-size:20px"><span>' + esc(d.sectionTitle) + "</span></div>";
        h += '<div class="el g-names w4" style="' + box(72, 570, 450, 160) + '">' + names.map(function (n) { return "<span>" + esc(n) + "</span>"; }).join("") + "</div>";
      } else if (d.sectionTitle) {
        h += '<div class="el g-sec w5" style="' + box(72, 590, 445, 50) + 'font-size:28px"><span>' + esc(d.sectionTitle) + "</span></div>";
      }
      /* footer: white entity logo, rule with diamonds, account */
      h += '<div class="el img" style="' + box(400, 772, 125, 44) + '"><img class="contain white-logo" style="object-position:right center" src="' + logoSrc(true) + '" alt=""></div>';
      h += '<div class="el g-foot-line" style="' + box(96, 797, 300, 1) + '"></div>';
      h += '<div class="el g-diamond" style="left:395px;top:794px"></div><div class="el g-diamond" style="left:88px;top:794px"></div>';
      if (d.account) h += '<p class="el w3" dir="ltr" style="' + box(14, 788, 70, 18) + 'font-size:10px;color:#fff;text-align:left;white-space:nowrap">&#120143; ' + esc(d.account) + "</p>";
      return h;
    }
  };

  /* ---------- UI: type buttons ---------- */
  var $ = function (id) { return document.getElementById(id); };
  var typesEl = $("types"), formEl = $("fields"), stage = $("stage"), statusEl = $("status");

  function buildTypes() {
    typesEl.innerHTML = "";
    TYPES.forEach(function (t) {
      var b = document.createElement("button");
      b.type = "button"; b.className = "type-btn"; b.setAttribute("role", "radio");
      b.setAttribute("aria-checked", String(t.id === state.type));
      b.innerHTML = esc(t.label) + "<small>" + esc(t.sub) + "</small>";
      b.addEventListener("click", function () { state.type = t.id; persist(); buildTypes(); buildForm(); render(); });
      typesEl.appendChild(b);
    });
    var tpl = cur().tpl;
    $("imageField").classList.toggle("hide", !(tpl === "announce" || tpl === "greeting"));
    document.querySelector("#barColors").closest(".field").classList.toggle("hide", tpl === "greeting");
  }

  /* ---------- UI: form ---------- */
  function buildForm() {
    var t = cur(), d = state.data[t.id];
    formEl.innerHTML = "";
    t.fields.forEach(function (k) {
      var def = F[k], wrap = document.createElement("div");
      wrap.className = "field";
      var id = "f-" + k;
      if (def.type === "timerange") {
        wrap.innerHTML = '<label for="f-timeFrom">' + esc(def.label) + '</label><div class="pair">' +
          '<input type="time" id="f-timeFrom" aria-label="من"><input type="time" id="f-timeTo" aria-label="إلى"></div>' +
          "<small>من — إلى (اتركي الثاني فارغاً لوقت واحد)</small>";
        formEl.appendChild(wrap);
        ["timeFrom", "timeTo"].forEach(function (kk) {
          var inp = $("f-" + kk); inp.value = d[kk] || "";
          inp.addEventListener("input", function () { d[kk] = inp.value; changed(); });
        });
        return;
      }
      if (def.type === "select") {
        wrap.innerHTML = '<label for="' + id + '">' + esc(def.label) + '</label><select id="' + id + '">' +
          def.options.map(function (o) { return '<option value="' + o[0] + '">' + esc(o[1]) + "</option>"; }).join("") + "</select>";
        formEl.appendChild(wrap);
        var se = $(id); se.value = d[k] || def.options[0][0];
        se.addEventListener("change", function () { d[k] = se.value; changed(); });
        return;
      }
      if (def.type === "stats") {
        buildStats(wrap, d, k, def);
        formEl.appendChild(wrap);
        return;
      }
      var label = '<label for="' + id + '">' + esc(def.label) + "</label>";
      var input = def.type === "textarea" ? '<textarea id="' + id + '"></textarea>'
        : '<input type="' + (def.type === "date" ? "date" : "text") + '" id="' + id + '">';
      wrap.innerHTML = label + input + (def.hint ? "<small>" + esc(def.hint) + "</small>" : "");
      formEl.appendChild(wrap);
      var el = $(id);
      el.value = d[k] || "";
      el.addEventListener("input", function () { d[k] = el.value; changed(); });
    });
  }

  function buildStats(wrap, d, k, def) {
    if (!Array.isArray(d[k])) d[k] = [];
    wrap.innerHTML = "<label>" + esc(def.label) + '</label><div class="stats-rows"></div>' +
      '<button type="button" class="link stats-add">+ إضافة إحصائية</button><small>' + esc(def.hint) + "</small>";
    var rowsEl = wrap.querySelector(".stats-rows"), addBtn = wrap.querySelector(".stats-add");
    function draw() {
      rowsEl.innerHTML = "";
      d[k].forEach(function (st, i) {
        var row = document.createElement("div");
        row.className = "stat-row";
        row.innerHTML = '<input type="text" placeholder="التسمية" aria-label="تسمية الإحصائية ' + (i + 1) + '">' +
          '<input type="text" placeholder="الرقم" dir="ltr" aria-label="رقم الإحصائية ' + (i + 1) + '">' +
          '<button type="button" class="link" aria-label="حذف">حذف</button>';
        var ins = row.querySelectorAll("input");
        ins[0].value = st.l || ""; ins[1].value = st.v || "";
        ins[0].addEventListener("input", function () { st.l = ins[0].value; changed(); });
        ins[1].addEventListener("input", function () { st.v = ins[1].value; changed(); });
        row.querySelector("button").addEventListener("click", function () { d[k].splice(i, 1); draw(); changed(); });
        rowsEl.appendChild(row);
      });
      addBtn.hidden = d[k].length >= 6;
    }
    addBtn.addEventListener("click", function () { d[k].push({ l: "", v: "" }); draw(); changed(); });
    draw();
  }

  var saveTimer = null;
  function changed() {
    render();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(persist, 300);
  }

  /* ---------- rendering + fitting ---------- */
  function fitAll() {
    var els = stage.querySelectorAll("[data-fit]");
    for (var i = 0; i < els.length; i++) {
      var el = els[i], size = parseFloat(el.getAttribute("data-fit")), min = Math.max(10, size * 0.5);
      el.style.fontSize = size + "px";
      var guard = 0;
      var tooBig = function () {
        var limit = el.style.maxHeight ? parseFloat(el.style.maxHeight) : el.clientHeight;
        return el.scrollHeight > limit + 3 || el.scrollWidth > el.clientWidth + 2;
      };
      while (tooBig() && size > min && guard++ < 60) {
        size -= 1; el.style.fontSize = size + "px";
      }
    }
  }

  function scalePreview() {
    var tpl = TPL[cur().tpl], box = $("previewBox");
    var avail = box.clientWidth - 32;
    var maxH = Math.max(380, window.innerHeight - 140);
    var s = Math.min(avail / tpl.w, maxH / tpl.h, 1.2);
    var inner = stage.parentNode;
    inner.style.width = Math.round(tpl.w * s) + "px";
    inner.style.height = Math.round(tpl.h * s) + "px";
    stage.style.transform = "scale(" + s + ")";
  }

  function render() {
    var t = cur(), tpl = TPL[t.tpl];
    stage.style.width = tpl.w + "px";
    stage.style.height = tpl.h + "px";
    stage.innerHTML = tpl.render(state.data[t.id]);
    $("sizeHint").textContent = "المقاس مطابق للقالب المعتمد (" + tpl.w + " × " + tpl.h + ")";
    fitAll();
    scalePreview();
  }

  /* ---------- logos / uploads ---------- */
  function readFile(input, cb) {
    var f = input.files && input.files[0];
    if (!f) return;
    var r = new FileReader();
    r.onload = function () { cb(r.result); };
    r.readAsDataURL(f);
  }

  function wireUploads() {
    var sel = $("mainLogo"), file = $("mainLogoFile");
    sel.value = state.mainLogo;
    sel.addEventListener("change", function () {
      if (sel.value === "custom") { file.click(); return; }
      state.mainLogo = sel.value; persist(); render();
    });
    file.addEventListener("change", function () {
      readFile(file, function (u) { state.customLogo = u; state.mainLogo = "custom"; render(); });
    });
    $("extraLogoFile").addEventListener("change", function () { readFile(this, function (u) { state.extraLogo = u; render(); }); });
    $("extraLogoClear").addEventListener("click", function () { state.extraLogo = null; $("extraLogoFile").value = ""; render(); });
    $("qrFile").addEventListener("change", function () { readFile(this, function (u) { state.qrImage = u; render(); }); });
    $("qrClear").addEventListener("click", function () { state.qrImage = null; state.qrLink = ""; $("qrFile").value = ""; $("qrLink").value = ""; persist(); render(); });
    $("qrLink").value = state.qrLink;
    $("qrLink").addEventListener("input", function () { state.qrLink = this.value; changed(); });
    $("graphicFile").addEventListener("change", function () { readFile(this, function (u) { state.graphic = u; render(); }); });
    $("graphicClear").addEventListener("click", function () { state.graphic = null; $("graphicFile").value = ""; render(); });

    var sw = $("barColors");
    sw.setAttribute("role", "radiogroup");
    BAR_COLORS.forEach(function (c) {
      var b = document.createElement("button");
      b.type = "button"; b.className = "swatch"; b.style.background = c;
      b.setAttribute("role", "radio"); b.setAttribute("aria-label", c);
      b.setAttribute("aria-checked", String(c === state.barColor));
      b.addEventListener("click", function () {
        state.barColor = c; persist();
        Array.prototype.forEach.call(sw.children, function (x) { x.setAttribute("aria-checked", String(x === b)); });
        render();
      });
      sw.appendChild(b);
    });

    $("resetBtn").addEventListener("click", function () {
      var t = cur();
      state.data[t.id] = JSON.parse(JSON.stringify(t.d));
      persist(); buildForm(); render();
    });
  }

  /* ---------- export ---------- */
  function fileName(ext) {
    var t = cur(), d = state.data[t.id];
    var base = (d.title || d.eventName || t.label || "اعلان").replace(/[\\/:*?"<>|\n]+/g, " ").trim().slice(0, 60);
    return t.label + " - " + base + "." + ext;
  }

  function snapshot() {
    var tpl = TPL[cur().tpl];
    var ratio = tpl.w > 1000 ? 2.5 : 3.4;
    var opts = {
      width: tpl.w, height: tpl.h, pixelRatio: ratio, cacheBust: false,
      filter: function (n) { return !(n.classList && n.classList.contains("ph-hint")); },
      style: { transform: "none", position: "relative", top: "0", left: "0", boxShadow: "none" }
    };
    if (document.fonts && document.fonts.ready) {
      return document.fonts.ready.then(function () { return window.htmlToImage.toPng(stage, opts); })
        .then(function () { return window.htmlToImage.toPng(stage, opts); }); /* second pass: Safari needs warm images/fonts */
    }
    return window.htmlToImage.toPng(stage, opts);
  }

  function download(url, name) {
    var a = document.createElement("a");
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
  }

  function busy(on, msg) {
    $("exportPng").disabled = on; $("exportPdf").disabled = on;
    statusEl.textContent = msg || "";
  }

  $("exportPng").addEventListener("click", function () {
    busy(true, "جارٍ تجهيز الصورة…");
    snapshot().then(function (url) {
      download(url, fileName("png"));
      busy(false, "تم تحميل الصورة.");
    }).catch(function (e) { console.error(e); busy(false, "تعذر التصدير، حاولي مرة أخرى."); });
  });

  $("exportPdf").addEventListener("click", function () {
    busy(true, "جارٍ تجهيز ملف PDF…");
    var tpl = TPL[cur().tpl];
    snapshot().then(function (url) {
      var jsPDF = window.jspdf.jsPDF;
      var doc = new jsPDF({ orientation: tpl.w > tpl.h ? "landscape" : "portrait", unit: "pt", format: [tpl.w, tpl.h], compress: true });
      doc.addImage(url, "PNG", 0, 0, tpl.w, tpl.h, undefined, "FAST");
      doc.save(fileName("pdf"));
      busy(false, "تم تحميل ملف PDF.");
    }).catch(function (e) { console.error(e); busy(false, "تعذر التصدير، حاولي مرة أخرى."); });
  });

  /* ---------- boot ---------- */
  var inner = document.createElement("div");
  inner.className = "preview-inner";
  stage.parentNode.insertBefore(inner, stage);
  inner.appendChild(stage);

  var yr = $("year"); if (yr) yr.textContent = String(new Date().getFullYear());
  wireUploads();
  buildTypes();
  buildForm();
  render();
  window.addEventListener("resize", scalePreview);
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(render);
})();
