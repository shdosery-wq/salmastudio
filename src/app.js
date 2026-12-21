/* منصة قوالب الإعلانات المعتمدة — جامعة الأميرة نورة بنت عبدالرحمن
 * All positions/sizes below are taken from the approved PowerPoint templates
 * قوالب الدعوة والاعلان والورش.pptx (1270×808 pt)، قالب شهادة.pptx (780×540)،
 * توقيع بريد.pptx (510×170)، بطاقة أعمال.pptx (255×142)، والعروض التقديمية (أسلوب الرسوم البيانية).
 * One CSS pixel on the stage = one point of the original template. */
(function () {
  "use strict";

  var A = {
    logo: { pnu: "assets/logo-pnu.png", deanship: "assets/logo-deanship.png" },
    footer: "assets/footer.png",
    ribbonAnnounce: "assets/ribbon-announce.png",
    ribbonInvite: "assets/ribbon-invite.png",
    certPattern: "assets/cert/pattern.png",
    sigBg: { ar: "assets/signature/bg-1.png", en: "assets/signature/bg-2.png", dept: "assets/signature/bg-3.png" },
    card: {
      logo: "assets/card/logo-white.png", loc: "assets/card/loc-white.png",
      mailW: "assets/card/mail-white.png", phoneW: "assets/card/phone-white.png",
      mailT: "assets/card/mail-teal.png", phoneT: "assets/card/phone-teal.png"
    },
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
    certTitle: { label: "عنوان الشهادة", type: "text" },
    issuer: { label: "السطر الأول (الجهة)", type: "text" },
    recipient: { label: "الاسم البارز", type: "text", hint: "مثال: الطالبة / نورة محمد" },
    certBody: { label: "نص الشهادة", type: "textarea" },
    signTitle: { label: "صفة الموقِّعة", type: "text" },
    signName: { label: "اسم الموقِّعة", type: "text" },
    bulk: { label: "إصدار شهادات متعددة (اختياري، اسم في كل سطر)", type: "textarea", hint: "كل سطر يحل محل الاسم البارز، ويُصدَّر ملف PDF واحد فيه شهادة لكل اسم" },
    sigStyle: { label: "نموذج التوقيع", type: "select", options: [["ar", "عربي (الاسم والمسمى)"], ["en", "إنجليزي (Name & Position)"], ["dept", "الإدارة / القسم (عربي وإنجليزي)"]] },
    nameAr: { label: "الاسم الثلاثي", type: "text" },
    titleAr: { label: "المسمى الوظيفي", type: "text" },
    deptAr: { label: "الإدارة - القسم", type: "text" },
    nameEn: { label: "Full name", type: "text", ltr: true },
    titleEn: { label: "Position / Job title", type: "text", ltr: true },
    deptEn: { label: "Administration - Department", type: "text", ltr: true },
    phone: { label: "رقم الهاتف", type: "text", ltr: true },
    email: { label: "البريد الإلكتروني", type: "text", ltr: true },
    address: { label: "العنوان", type: "text", ltr: true },
    cardStyle: { label: "نموذج الوجه الخلفي", type: "select", options: [["teal", "نصف سفلي أخضر مزرق"], ["white", "خلفية بيضاء مع شريط سفلي"]] },
    period: { label: "الفترة / التاريخ (اختياري)", type: "text" },
    summary: { label: "ملخص التقرير (اختياري)", type: "textarea" },
    chartTitle: { label: "عنوان الرسم البياني", type: "text" },
    chartType: { label: "شكل الإحصائيات", type: "select", options: [["bars", "رسم بياني بالأعمدة"], ["donuts", "نسب دائرية (للأرقام من 100)"]] },
    stats: { label: "الإحصائيات (حتى 6)", type: "stats", hint: "يمكن إضافة رمز بعد الرقم مثل % أو +" }
  };

  /* ---------- types ---------- */
  var CERT_FIELDS = ["certTitle", "issuer", "recipient", "certBody", "signTitle", "signName", "bulk"];
  var GROUPS = [["ann", "الإعلانات والتقارير"], ["cert", "الشهادات"], ["id", "التوقيع وبطاقة الأعمال"]];
  var TYPES = [
    {
      id: "workshop", label: "ورشة عمل", sub: "قالب ورشة", tpl: "workshop", group: "ann",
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
      id: "dialogue", label: "جلسة حوارية", sub: "قالب ورشة", tpl: "workshop", group: "ann",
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
      id: "event", label: "فعالية", sub: "قالب دعوة", tpl: "invite", group: "ann",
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
      id: "announce", label: "إعلان عام", sub: "قالب إعلان", tpl: "announce", group: "ann",
      fields: ["title", "body", "contact", "note"],
      d: {
        title: "عنوان الإعلان",
        body: "هذا النص مثال يمكن أن يستبدل في نفس المساحة، ويكتب فيه نص الإعلان بشكل مختصر وواضح.",
        contact: "email@pnu.edu.sa",
        note: ""
      }
    },
    {
      id: "report", label: "تقرير وإحصائيات", sub: "قالب تقرير", tpl: "report", group: "ann",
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
      id: "national", label: "اليوم الوطني", sub: "قالب تهنئة (شهادة)", tpl: "cert", group: "ann",
      fields: ["issuer", "recipient", "certBody", "signTitle", "signName"],
      d: {
        certTitle: "تهنئة",
        issuer: "تهنئ عمادة البحث العلمي والمكتبات بجامعة الأميرة نورة بنت عبدالرحمن",
        recipient: "القيادة الرشيدة والشعب السعودي الكريم",
        certBody: "بمناسبة اليوم الوطني السعودي 96\nدام عزّك يا وطن",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "",
        bulk: ""
      }
    },
    {
      id: "eid", label: "الأعياد", sub: "قالب تهنئة (شهادة)", tpl: "cert", group: "ann",
      fields: ["issuer", "recipient", "certBody", "signTitle", "signName"],
      d: {
        certTitle: "تهنئة",
        issuer: "تهنئ عمادة البحث العلمي والمكتبات بجامعة الأميرة نورة بنت عبدالرحمن",
        recipient: "منسوبات الجامعة وطالباتها",
        certBody: "بمناسبة عيد الفطر المبارك\nأعاده الله علينا وعليكم بالخير واليمن والبركات",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "",
        bulk: ""
      }
    },
    {
      id: "c-thanks", label: "شكر وتقدير", sub: "قالب شهادة", tpl: "cert", group: "cert",
      fields: CERT_FIELDS,
      d: {
        certTitle: "شهادة شكر وتقدير",
        issuer: "تتقدم عمادة البحث العلمي والمكتبات",
        recipient: "للطالبة / اسم الطالبة",
        certBody: "بوافر الشكر والتقدير لما بذلته من جهد في (ــــــــ)\nمتمنين لها دوام التوفيق والنجاح",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "د. (ــــــــ)",
        bulk: ""
      }
    },
    {
      id: "c-attend", label: "شهادة حضور", sub: "قالب شهادة", tpl: "cert", group: "cert",
      fields: CERT_FIELDS,
      d: {
        certTitle: "شهادة حضور",
        issuer: "تشهد عمادة البحث العلمي والمكتبات بجامعة الأميرة نورة بنت عبدالرحمن بأن",
        recipient: "الطالبة / اسم الطالبة",
        certBody: "قد حضرت (ــــــــ) خلال الفصل الدراسي الثاني للعام (ــــ) وبناءً عليه تم منحها هذه الشهادة\nسائلين الله لها دوام التوفيق والنجاح",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "د. (ــــــــ)",
        bulk: ""
      }
    },
    {
      id: "c-volunteer", label: "شهادة تطوع", sub: "قالب شهادة", tpl: "cert", group: "cert",
      fields: CERT_FIELDS,
      d: {
        certTitle: "شهادة تطوع",
        issuer: "تشهد عمادة البحث العلمي والمكتبات بجامعة الأميرة نورة بنت عبدالرحمن بأن",
        recipient: "الطالبة / اسم الطالبة",
        certBody: "قد ساهمت في (العمل التطوعي) يوم (ــــ) التاريخ (ــــ)هـ الموافق (ــــ)م\nبواقع (ــ) ساعة تطوعية، وبناءً عليه مُنحت هذه الشهادة",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "د. (ــــــــ)",
        bulk: ""
      }
    },
    {
      id: "c-congrats", label: "شهادة تهنئة", sub: "قالب شهادة", tpl: "cert", group: "cert",
      fields: CERT_FIELDS,
      d: {
        certTitle: "تهنئة",
        issuer: "تهنئ عمادة البحث العلمي والمكتبات بجامعة الأميرة نورة بنت عبدالرحمن",
        recipient: "الطالبة / اسم الطالبة",
        certBody: "لـ (ــــــــ)\nمتمنين لها دوام التوفيق والنجاح",
        signTitle: "عميدة البحث العلمي والمكتبات",
        signName: "د. (ــــــــ)",
        bulk: ""
      }
    },
    {
      id: "signature", label: "توقيع البريد", sub: "قالب توقيع بريد", tpl: "signature", group: "id",
      fields: ["sigStyle", "nameAr", "titleAr", "deptAr", "nameEn", "titleEn", "deptEn", "phone"],
      d: {
        sigStyle: "ar",
        nameAr: "الاسم الثلاثي هنا", titleAr: "المسمى الوظيفي", deptAr: "عمادة البحث العلمي والمكتبات",
        nameEn: "Full Name Here", titleEn: "Position", deptEn: "Deanship of Scientific Research and Libraries",
        phone: "(+966) 11 820 0000"
      }
    },
    {
      id: "card", label: "بطاقة أعمال", sub: "قالب بطاقة أعمال", tpl: "card", group: "id",
      fields: ["cardStyle", "nameAr", "titleAr", "nameEn", "titleEn", "email", "phone", "address"],
      d: {
        cardStyle: "teal",
        nameAr: "الاسم الثلاثي هنا", titleAr: "المسمى الوظيفي",
        nameEn: "Full Name Here", titleEn: "Job Title",
        email: "name@pnu.edu.sa", phone: "(+966) 11 820 0000",
        address: "Kingdom of Saudi Arabia, Riyadh - King Khalid International Airport Rd."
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

  /* قالب شهادة (780×540) — also used for اليوم الوطني / الأعياد (layout «تهنئة») */
  TPL.cert = {
    w: 780, h: 540,
    render: function (d) {
      var h = '<div class="el img" style="' + box(24, 6, 127, 127) + '"><img src="' + A.certPattern + '" alt=""></div>';
      h += '<div class="el img" style="' + box(545, -18, 234, 143) + '"><img class="contain" src="' + logoSrc() + '" alt=""></div>';
      h += '<div class="el" style="' + box(0, 519, 780, 21) + 'background:#007882"></div>';
      h += '<div class="el" style="' + box(531, 513, 248, 6) + 'background:#00D273"></div>';
      h += '<p class="el t c w5" data-fit="31" style="' + box(150, 120, 480, 54) + 'font-size:31px;color:#00D273;white-space:nowrap">' + esc(d.certTitle) + "</p>";
      if (d.issuer) h += '<div class="el vcenter" style="' + box(70, 196, 640, 52) + '"><p class="t c w4" data-fit="18" style="font-size:18px;color:#007882;max-height:52px">' + esc(d.issuer) + "</p></div>";
      if (d.recipient) h += '<p class="el t c w7" data-fit="22" style="' + box(70, 258, 640, 44) + 'font-size:22px;color:#00D273;white-space:nowrap">' + esc(d.recipient) + "</p>";
      if (d.certBody) h += '<p class="el t c w4" data-fit="18" style="' + box(51, 314, 676, 96) + 'font-size:18px;color:#007882;line-height:1.55">' + esc(d.certBody) + "</p>";
      if (d.signTitle || d.signName) h += '<div class="el c" style="' + box(16, 422, 240, 80) + 'font-size:13px;line-height:1.5">' +
        '<p class="w5">' + esc(d.signTitle) + '</p><p class="w4" style="margin-top:14px">' + esc(d.signName) + "</p></div>";
      h += '<p class="el c w5" style="' + box(622, 423, 105, 21) + 'font-size:12px">الختم</p>';
      return h;
    }
  };

  /* قالب توقيع بريد (510×170) */
  TPL.signature = {
    w: 510, h: 170,
    render: function (d) {
      var v = A.sigBg[d.sigStyle] ? d.sigStyle : "ar";
      var h = '<div class="el img" style="' + box(0, 0, 510, 170) + '"><img src="' + A.sigBg[v] + '" alt=""></div>';
      var ph = '<p class="el w4" dir="ltr" style="BOX;font-size:11px;white-space:nowrap;text-align:right">' + esc(d.phone) + "</p>";
      if (v === "ar") {
        h += '<p class="el t r w5" data-fit="14" style="' + box(102, 33, 170, 24) + 'font-size:14px;color:#00747E;white-space:nowrap">' + esc(d.nameAr) + "</p>";
        h += '<p class="el t r w4" data-fit="11" style="' + box(102, 55, 170, 18) + 'font-size:11px;white-space:nowrap">' + esc(d.titleAr) + "</p>";
        h += '<p class="el t r w4" data-fit="11" style="' + box(102, 72, 170, 18) + 'font-size:11px;white-space:nowrap">' + esc(d.deptAr) + "</p>";
        h += ph.replace("BOX", box(130, 106, 126, 18));
      } else if (v === "en") {
        h += '<p class="el t w5" dir="ltr" data-fit="14" style="' + box(241, 36, 190, 24) + 'font-size:14px;color:#00747E;white-space:nowrap;text-align:left">' + esc(d.nameEn) + "</p>";
        h += '<p class="el t w4" dir="ltr" data-fit="11" style="' + box(241, 58, 190, 18) + 'font-size:11px;white-space:nowrap;text-align:left">' + esc(d.titleEn) + "</p>";
        h += '<p class="el t w4" dir="ltr" data-fit="11" style="' + box(241, 74, 190, 18) + 'font-size:11px;white-space:nowrap;text-align:left">' + esc(d.deptEn) + "</p>";
        h += ph.replace("BOX", box(258, 105, 126, 18)).replace("text-align:right", "text-align:left");
      } else {
        h += '<p class="el t r w4" data-fit="11.5" style="' + box(170, 33, 116, 38) + 'font-size:11.5px;color:#00747E;line-height:1.3">' + esc(d.deptAr) + "</p>";
        h += '<p class="el t r w4" dir="ltr" data-fit="11.5" style="' + box(170, 74, 116, 38) + 'font-size:11.5px;color:#00747E;line-height:1.3;text-align:right">' + esc(d.deptEn) + "</p>";
        h += ph.replace("BOX", box(14, 113, 126, 18));
      }
      return h;
    }
  };

  /* قالب بطاقة أعمال (255×142، وجهان) */
  var CARD_H = 142, CARD_GAP = 16;
  TPL.card = {
    w: 255, h: CARD_H * 2 + CARD_GAP, pages: [[0, CARD_H], [CARD_H + CARD_GAP, CARD_H]],
    render: function (d) {
      var logo = state.mainLogo === "pnu" ? A.card.logo : logoSrc();
      var front = '<div class="el" style="' + box(0, 0, 255, 142) + 'background:#007580"></div>' +
        '<div class="el img" style="' + box(64, 32, 126, 77) + '"><img class="contain' + (state.mainLogo === "pnu" ? "" : " white-logo") + '" src="' + logo + '" alt=""></div>';
      var teal = d.cardStyle !== "white";
      var back = "";
      back += teal ? '<div class="el" style="' + box(0, 64, 255, 78) + 'background:#00747E"></div>'
                   : '<div class="el" style="' + box(0, 122, 255, 20) + 'background:#00747E"></div>';
      back += '<p class="el t r w5" data-fit="9" style="' + box(128, 10, 120, 14) + 'font-size:9px;color:#007580;white-space:nowrap">' + esc(d.nameAr) + "</p>";
      back += '<p class="el t r w5" data-fit="7" style="' + box(128, 25, 120, 12) + 'font-size:7px;color:#8C8C8C;white-space:nowrap">' + esc(d.titleAr) + "</p>";
      back += '<p class="el t w5" dir="ltr" data-fit="9" style="' + box(7, 10, 118, 14) + 'font-size:9px;color:#007580;white-space:nowrap;text-align:left">' + esc(d.nameEn) + "</p>";
      back += '<p class="el t w5" dir="ltr" data-fit="7" style="' + box(7, 25, 118, 12) + 'font-size:7px;color:#8C8C8C;white-space:nowrap;text-align:left">' + esc(d.titleEn) + "</p>";
      var col = teal ? "#fff" : "#00747E";
      if (d.email) back += '<div class="el img" style="' + box(8, 87, 10, 7) + '"><img class="contain" src="' + (teal ? A.card.mailW : A.card.mailT) + '" alt=""></div>' +
        '<p class="el w4" dir="ltr" style="' + box(22, 85, 200, 11) + 'font-size:7px;color:' + col + ';white-space:nowrap;text-align:left">' + esc(d.email) + "</p>";
      if (d.phone) back += '<div class="el img" style="' + box(9, 103, 9, 9) + '"><img class="contain" src="' + (teal ? A.card.phoneW : A.card.phoneT) + '" alt=""></div>' +
        '<p class="el w4" dir="ltr" style="' + box(22, 102, 200, 11) + 'font-size:7px;color:' + col + ';white-space:nowrap;text-align:left">' + esc(d.phone) + "</p>";
      if (d.address) back += '<div class="el img" style="' + box(10, 126, 7, 10) + '"><img class="contain" src="' + A.card.loc + '" alt=""></div>' +
        '<p class="el t w4" dir="ltr" data-fit="6.5" style="' + box(21, 125, 228, 11) + 'font-size:6.5px;color:#fff;white-space:nowrap;text-align:left">' + esc(d.address) + "</p>";
      return '<div class="page" style="' + box(0, 0, 255, CARD_H) + '">' + front + "</div>" +
        '<div class="page" style="' + box(0, CARD_H + CARD_GAP, 255, CARD_H) + '">' + back + "</div>";
    }
  };

  /* ---------- UI: type buttons ---------- */
  var $ = function (id) { return document.getElementById(id); };
  var typesEl = $("types"), formEl = $("fields"), stage = $("stage"), statusEl = $("status");

  /* which options of section ٣ each template uses */
  var UI = {
    workshop: ["fLogo", "fExtra", "fQr", "fBar"], invite: ["fLogo", "fExtra", "fQr", "fBar"],
    report: ["fLogo", "fExtra", "fQr", "fBar"], announce: ["fLogo", "fExtra", "fQr", "imageField", "fBar"],
    cert: ["fLogo"], card: ["fLogo"], signature: []
  };

  function buildTypes() {
    typesEl.innerHTML = "";
    GROUPS.forEach(function (g) {
      var head = document.createElement("p");
      head.className = "type-group"; head.textContent = g[1];
      typesEl.appendChild(head);
      TYPES.filter(function (t) { return t.group === g[0]; }).forEach(function (t) {
        var b = document.createElement("button");
        b.type = "button"; b.className = "type-btn"; b.setAttribute("role", "radio");
        b.setAttribute("aria-checked", String(t.id === state.type));
        b.innerHTML = esc(t.label) + "<small>" + esc(t.sub) + "</small>";
        b.addEventListener("click", function () { state.type = t.id; persist(); buildTypes(); buildForm(); render(); });
        typesEl.appendChild(b);
      });
    });
    var show = UI[cur().tpl] || [];
    ["fLogo", "fExtra", "fQr", "imageField", "fBar"].forEach(function (id) { $(id).classList.toggle("hide", show.indexOf(id) < 0); });
    $("assetsBlock").classList.toggle("hide", show.length === 0);
    $("signatureNote").classList.toggle("hide", cur().tpl !== "signature");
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
        : '<input type="' + (def.type === "date" ? "date" : "text") + '" id="' + id + '"' + (def.ltr ? ' dir="ltr"' : "") + ">";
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
      var el = els[i], size = parseFloat(el.getAttribute("data-fit")), min = Math.max(5, size * 0.5);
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
    stage.classList.toggle("multi", !!tpl.pages);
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
    var base = (d.title || d.eventName || d.nameAr || (t.tpl === "cert" ? d.recipient : "") || t.label || "اعلان").replace(/[\\/:*?"<>|\n]+/g, " ").trim().slice(0, 60);
    return t.label + " - " + base + "." + ext;
  }

  function pixelRatio(w) { return w >= 1000 ? 2.5 : w >= 700 ? 4 : w >= 400 ? 3 : 8; }

  /* node defaults to the whole stage; w/h are its size in template points */
  function snapshot(node, w, h) {
    var tpl = TPL[cur().tpl];
    node = node || stage; w = w || tpl.w; h = h || tpl.h;
    var opts = {
      width: w, height: h, pixelRatio: pixelRatio(tpl.w), cacheBust: false,
      filter: function (n) { return !(n.classList && n.classList.contains("ph-hint")); },
      style: { transform: "none", position: "relative", top: "0", left: "0", right: "auto", bottom: "auto", boxShadow: "none", margin: "0" }
    };
    var ready = document.fonts && document.fonts.ready ? document.fonts.ready : Promise.resolve();
    return ready.then(function () { return window.htmlToImage.toPng(node, opts); })
      .then(function () { return window.htmlToImage.toPng(node, opts); }); /* second pass: Safari needs warm images/fonts */
  }

  /* every PDF page as [dataUrl, w, h] — card faces, or one certificate per name */
  function pdfPages() {
    var t = cur(), tpl = TPL[t.tpl], d = state.data[t.id];
    if (tpl.pages) {
      /* each face is copied into its own off-screen stage, then captured */
      var nodes = stage.querySelectorAll(".page"), out = [], i = 0;
      var next = function () {
        if (i >= nodes.length) return Promise.resolve(out);
        var ph = tpl.pages[i][1], tmp = document.createElement("div");
        tmp.className = "stage";
        tmp.style.cssText = "position:fixed;left:-10000px;top:0;width:" + tpl.w + "px;height:" + ph + "px";
        tmp.innerHTML = nodes[i].innerHTML;
        document.body.appendChild(tmp);
        return snapshot(tmp, tpl.w, ph).then(function (u) {
          tmp.remove(); out.push([u, tpl.w, ph]); i++; return next();
        }, function (e) { tmp.remove(); throw e; });
      };
      return next();
    }
    var names = t.fields.indexOf("bulk") >= 0 ? lines(d.bulk) : [];
    if (!names.length) return snapshot().then(function (u) { return [[u, tpl.w, tpl.h]]; });
    var res = [], k = 0, original = d.recipient;
    var step = function () {
      if (k >= names.length) { d.recipient = original; render(); return Promise.resolve(res); }
      d.recipient = names[k];
      render();
      busy(true, "جارٍ تجهيز الشهادة " + (k + 1) + " من " + names.length + "…");
      return snapshot().then(function (u) { res.push([u, tpl.w, tpl.h]); k++; return step(); });
    };
    return step().catch(function (e) { d.recipient = original; render(); throw e; });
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
    pdfPages().then(function (pages) {
      var jsPDF = window.jspdf.jsPDF, doc = null;
      pages.forEach(function (p) {
        var o = p[1] > p[2] ? "landscape" : "portrait";
        if (!doc) doc = new jsPDF({ orientation: o, unit: "pt", format: [p[1], p[2]], compress: true });
        else doc.addPage([p[1], p[2]], o);
        doc.addImage(p[0], "PNG", 0, 0, p[1], p[2], undefined, "FAST");
      });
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
