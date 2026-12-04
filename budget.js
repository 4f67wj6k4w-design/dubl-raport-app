/* ГК КРАШМАШ — вкладка «Бюджет нового объекта» (страница руководителя), версия 2.4.
   Плановый бюджет до начала работ: объёмы и расценки для заказчика, техника (машино-часы),
   персонал, вывоз и утилизация, субподряд и материалы, накладные, резерв, НДС, маржа.
   Хранение: на этом устройстве (localStorage) + файл для переноса на другое устройство.
   Выгрузка: Excel (.xlsx с формулами, границы, выравнивание по центру), печать / PDF, текст.
   Цен и норм по умолчанию НЕТ: все расценки вводит руководитель. */
(function () {
  "use strict";
  var LS = "raport2-budgets", LSCUR = "raport2-budget-cur";
  var VAT_DEFAULT = 22; // НДС с 01.01.2026; поле редактируемое

  /* ---------- справочники наименований (без цен) ---------- */
  var DL = {
    work: ["Демонтаж здания (снос)", "Демонтаж фундаментов", "Разборка конструкций вручную", "Разработка грунта", "Обратная засыпка", "Устройство шпунтового ограждения", "Извлечение шпунта", "Водопонижение (работа системы)", "Погрузка и вывоз отходов", "Подготовительные работы"],
    unit: ["м³", "м²", "т", "м", "п.м", "шт", "компл.", "сут", "маш.-ч"],
    mach: ["Экскаватор гусеничный с гидромолотом", "Экскаватор-разрушитель с высотной стрелой", "Экскаватор гусеничный с ножницами", "Экскаватор гусеничный (ковш)", "Погрузчик фронтальный", "Мини-погрузчик", "Самосвал", "Вибропогружатель / копёр для шпунта", "Буровая установка", "Кран автомобильный", "Насосная станция водопонижения", "Дизель-генератор"],
    staff: ["Руководитель проекта", "Прораб", "Мастер", "Машинист экскаватора", "Водитель погрузчика", "Газорезчик", "Сварщик", "Разнорабочий", "Геодезист", "Охрана"],
    haul: ["Бетонный бой", "Кирпичный бой", "Грунт", "Смешанные строительные отходы", "Асфальтобетон", "Древесные отходы"],
    sub: ["Шпунт (покупка / аренда)", "Водопонижение (субподряд)", "Геодезия (субподряд)", "Ограждение площадки", "Проектная документация (ППР)", "Электроснабжение площадки", "Бытовой городок"],
    inc: ["Металлолом", "Возвратный шпунт"]
  };

  /* ---------- разделы: поля строк ---------- */
  // f: [ключ, подпись, тип]  тип: t — текст, n — число, u — ед. изм., s — выбор
  var SEC = {
    works: { t: "Объёмы работ и цена для заказчика", hint: "Выручка = объём × цена за единицу без НДС. Темп = объём ÷ рабочих дней срока.", dl: "work",
      f: [["n", "Работа", "t"], ["u", "Ед.", "u"], ["q", "Объём", "n"], ["p", "Цена, ₽/ед. без НДС", "n"]] },
    mach: { t: "Техника", hint: "Маш.-ч = шт × дней × маш.-ч в день на 1 ед. Сумма = маш.-ч × ставка + мобилизация (доставка туда и обратно).", dl: "mach",
      f: [["n", "Техника", "t"], ["own", "Чья", "s"], ["c", "Шт", "n"], ["d", "Дней на объекте", "n"], ["h", "Маш.-ч в день на 1 ед.", "n"], ["r", "Ставка, ₽/маш.-ч", "n"], ["mob", "Мобилизация, ₽", "n"]] },
    staff: { t: "Персонал", hint: "Чел.-дн = человек × дней. Сумма = чел.-дн × ставка.", dl: "staff",
      f: [["n", "Должность", "t"], ["c", "Человек", "n"], ["d", "Дней", "n"], ["r", "Ставка, ₽/чел.-дн", "n"]] },
    haul: { t: "Вывоз и утилизация", hint: "Рейсов = объём ÷ м³ в кузове (с округлением вверх). Сумма = рейсы × тариф + объём × утилизация.", dl: "haul",
      f: [["n", "Материал", "t"], ["v", "Объём, м³", "n"], ["k", "м³ в кузове", "n"], ["tr", "Тариф, ₽/рейс", "n"], ["ut", "Утилизация, ₽/м³", "n"]] },
    sub: { t: "Субподряд и материалы", hint: "Сумма = количество × цена.", dl: "sub",
      f: [["n", "Наименование", "t"], ["u", "Ед.", "u"], ["q", "Кол-во", "n"], ["p", "Цена, ₽/ед.", "n"]] },
    inc: { t: "Дополнительный доход (лом и пр.)", hint: "Уменьшает итоговые затраты. Указывайте только то, что реально будет продано.", dl: "inc",
      f: [["n", "Наименование", "t"], ["u", "Ед.", "u"], ["q", "Кол-во", "n"], ["p", "Цена, ₽/ед.", "n"]] }
  };
  var ORDER = ["works", "mach", "staff", "haul", "sub", "inc"];

  /* ---------- утилиты ---------- */
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, txt) { var e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; }
  function num(v) { if (v == null || v === "") return 0; var x = parseFloat(String(v).replace(/\s| /g, "").replace(",", ".")); return isFinite(x) ? x : 0; }
  function has(v) { return v != null && String(v).trim() !== ""; }
  function fmt(v, d) { if (v == null || !isFinite(v)) return "—"; return Number(v).toLocaleString("ru-RU", { maximumFractionDigits: d == null ? 2 : d, minimumFractionDigits: 0 }); }
  function rub(v) { return v == null || !isFinite(v) ? "—" : fmt(Math.round(v), 0) + " ₽"; }
  function pct(v) { return v == null || !isFinite(v) ? "—" : fmt(v * 100, 1) + " %"; }
  function ru(s) { return s ? s.slice(8, 10) + "." + s.slice(5, 7) + "." + s.slice(0, 4) : ""; }
  function uid() { return "b" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
  function sget(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
  function sset(k, v) { try { localStorage.setItem(k, v); return true; } catch (e) { return false; } }

  function blank() {
    return { id: uid(), v: 1, created: new Date().toISOString(), saved: null,
      name: "", client: "", addr: "", region: "msk", mgr: "", start: "", end: "", wpw: 6,
      mainQ: "", mainU: "м³", oh: "", res: "", vat: String(VAT_DEFAULT), target: "", priceMode: "works", priceManual: "", note: "",
      works: [], mach: [], staff: [], haul: [], sub: [], inc: [] };
  }
  function loadAll() { try { var o = JSON.parse(sget(LS) || "{}"); return o && typeof o === "object" ? o : {}; } catch (e) { return {}; } }
  function saveAll(all) { return sset(LS, JSON.stringify(all)); }

  /* ---------- расчёт ---------- */
  function workdays(a, b, perWeek) {
    if (!a || !b) return null;
    var d = new Date(a + "T12:00:00"), e = new Date(b + "T12:00:00"); if (!(e >= d)) return null;
    var n = 0, cal = 0;
    while (d <= e && cal < 4000) { var w = d.getDay(); cal++; if (perWeek >= 7 || (perWeek === 6 ? w !== 0 : (w !== 0 && w !== 6))) n++; d.setDate(d.getDate() + 1); }
    return { work: n, cal: cal };
  }
  function rowCalc(sec, r) {
    switch (sec) {
      case "works": return { sum: num(r.q) * num(r.p), tempo: null };
      case "mach": var mh = num(r.c) * num(r.d) * num(r.h); return { mh: mh, sum: mh * num(r.r) + num(r.mob) };
      case "staff": var md = num(r.c) * num(r.d); return { md: md, sum: md * num(r.r) };
      case "haul": var k = num(r.k), trips = k > 0 ? Math.ceil(num(r.v) / k) : 0; return { trips: trips, sum: trips * num(r.tr) + num(r.v) * num(r.ut) };
      default: return { sum: num(r.q) * num(r.p) };
    }
  }
  function calc(B) {
    var R = { sec: {}, warn: [] };
    var wd = workdays(B.start, B.end, num(B.wpw) || 6); R.wd = wd;
    ORDER.forEach(function (s) {
      var t = { sum: 0, mh: 0, md: 0, trips: 0, rows: [] };
      (B[s] || []).forEach(function (r) { var c = rowCalc(s, r); t.rows.push(c); t.sum += c.sum || 0; t.mh += c.mh || 0; t.md += c.md || 0; t.trips += c.trips || 0; });
      R.sec[s] = t;
    });
    R.direct = R.sec.mach.sum + R.sec.staff.sum + R.sec.haul.sum + R.sec.sub.sum;
    R.ohP = num(B.oh) / 100; R.resP = num(B.res) / 100; R.vatP = num(B.vat) / 100; R.tgt = has(B.target) ? num(B.target) / 100 : null;
    R.overhead = R.direct * R.ohP;
    R.reserve = (R.direct + R.overhead) * R.resP;
    R.cost = R.direct + R.overhead + R.reserve;
    R.extra = R.sec.inc.sum;
    R.revWorks = R.sec.works.sum;
    R.revenue = B.priceMode === "manual" ? (has(B.priceManual) ? num(B.priceManual) : null) : (R.revWorks > 0 ? R.revWorks : null);
    R.profit = R.revenue != null ? R.revenue + R.extra - R.cost : null;
    R.margin = R.revenue ? R.profit / R.revenue : null;
    R.withVat = R.revenue != null ? R.revenue * (1 + R.vatP) : null;
    R.recPrice = R.tgt != null && R.tgt < 1 && R.cost > 0 ? (R.cost - R.extra) / (1 - R.tgt) : null;
    R.unit = num(B.mainQ) > 0 && R.cost > 0 ? R.cost / num(B.mainQ) : null;
    R.unitRev = num(B.mainQ) > 0 && R.revenue ? R.revenue / num(B.mainQ) : null;
    // проверки
    if (!wd) R.warn.push(["warn", "Не заданы сроки работ — темп и проверка дней техники не считаются."]);
    if (wd) {
      (B.mach || []).forEach(function (r) { if (num(r.d) > wd.cal) R.warn.push(["bad", "Техника «" + (r.n || "без названия") + "»: дней на объекте (" + fmt(num(r.d), 0) + ") больше срока работ (" + wd.cal + " кал. дн.)."]); });
      (B.staff || []).forEach(function (r) { if (num(r.d) > wd.cal) R.warn.push(["bad", "Персонал «" + (r.n || "без названия") + "»: дней (" + fmt(num(r.d), 0) + ") больше срока работ."]); });
    }
    var miss = [];
    (B.works || []).forEach(function (r) { if (num(r.q) > 0 && !num(r.p) && B.priceMode !== "manual") miss.push(r.n || "работа без названия"); });
    (B.mach || []).forEach(function (r) { if (num(r.c) > 0 && !num(r.r)) miss.push(r.n || "техника без названия"); });
    (B.staff || []).forEach(function (r) { if (num(r.c) > 0 && !num(r.r)) miss.push(r.n || "должность без названия"); });
    (B.haul || []).forEach(function (r) { if (num(r.v) > 0 && !num(r.tr) && !num(r.ut)) miss.push(r.n || "материал без названия"); });
    (B.haul || []).forEach(function (r) { if (num(r.v) > 0 && !num(r.k)) R.warn.push(["bad", "Вывоз «" + (r.n || "без названия") + "»: не указан объём кузова — рейсы не посчитаны."]); });
    if (miss.length) R.warn.push(["warn", "Не задана цена: " + miss.slice(0, 6).join("; ") + (miss.length > 6 ? " и ещё " + (miss.length - 6) : "") + "."]);
    if (!has(B.oh)) R.warn.push(["warn", "Не указан процент накладных расходов."]);
    if (R.revenue == null) R.warn.push(["warn", "Выручка не определена: заполните цены работ или договорную цену."]);
    if (R.margin != null && R.margin < 0) R.warn.push(["bad", "Объект убыточный: прибыль " + rub(R.profit) + "."]);
    else if (R.margin != null && R.tgt != null && R.margin < R.tgt) R.warn.push(["bad", "Рентабельность " + pct(R.margin) + " ниже целевой " + pct(R.tgt) + ". Цена при целевой рентабельности: " + rub(R.recPrice) + " без НДС."]);
    return R;
  }

  /* ---------- состояние и сохранение ---------- */
  var ALL = loadAll(), B = null, tmr = null, built = false;
  function pick(id) { B = ALL[id] || null; if (!B) { B = blank(); ALL[B.id] = B; } sset(LSCUR, B.id); }
  function persist(quiet) {
    B.saved = new Date().toISOString(); ALL[B.id] = B;
    var ok = saveAll(ALL); var s = $("bd-saved");
    if (s) { s.textContent = ok ? "Сохранено на этом устройстве в " + new Date().toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit" }) : "Не удалось сохранить: память браузера заполнена. Скачайте файл бюджета."; s.className = "hint" + (ok ? "" : " bad"); }
    if (!quiet) drawList();
  }
  function changed() { clearTimeout(tmr); tmr = setTimeout(function () { persist(true); drawList(); }, 600); drawResult(); }

  /* ---------- оформление вкладки ---------- */
  function css() {
    if ($("bd-css")) return;
    var s = el("style"); s.id = "bd-css";
    s.textContent = [
      ".bd-g{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;align-items:end}",
      ".bd-g .w2{grid-column:span 2}@media(max-width:420px){.bd-g .w2{grid-column:auto}}",
      ".bd-it{border:1px solid var(--line);border-radius:var(--r);padding:10px;margin-top:10px;background:var(--bg)}",
      ".bd-it .bd-g{grid-template-columns:repeat(auto-fit,minmax(118px,1fr))}",
      ".bd-it .nm{grid-column:1/-1}",
      ".bd-res{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-top:8px;font-size:14px;color:var(--muted);flex-wrap:wrap}",
      ".bd-res b{font-family:var(--f-num);color:var(--fg);font-weight:600}",
      ".bd-del{min-height:36px;min-width:36px;padding:0 10px}",
      ".bd-tot{display:flex;justify-content:space-between;gap:10px;margin-top:12px;padding-top:10px;border-top:2px solid var(--line);font-weight:600;flex-wrap:wrap}",
      ".bd-tot b{font-family:var(--f-num)}",
      ".bd-bar{display:flex;gap:8px;flex-wrap:wrap;margin-top:10px}",
      ".bd-bar .btn{flex:1 1 150px}",
      ".bd-w{margin-top:8px;padding:8px 10px;border-radius:8px;background:var(--sunk);border-left:4px solid var(--warn);font-size:14px}",
      ".bd-w.bad{border-left-color:var(--bad)}",
      ".bd-plan{display:inline-block;font-size:11px;letter-spacing:.06em;text-transform:uppercase;background:var(--sunk);color:var(--muted);border-radius:999px;padding:2px 8px}",
      "table.bd-t td,table.bd-t th{text-align:center}table.bd-t td:first-child,table.bd-t th:first-child{text-align:left}",
      "table.bd-t tr.tot td{font-weight:700;border-top:2px solid var(--line)}",
      ".bd-kpi b.bad{color:var(--bad)}.bd-kpi b.ok{color:var(--ok)}",
      "#bd-print{display:none}",
      "@media print{html body *{visibility:hidden}#bd-print,#bd-print *{visibility:visible}#bd-print{display:block;position:absolute;left:0;top:0;width:100%;color:#000;background:#fff;font:11pt Arial,sans-serif}",
      "#bd-print h1{font-size:16pt;margin:0 0 4px;color:#2E671F}#bd-print h2{font-size:12pt;margin:14px 0 6px;color:#2E671F}",
      "#bd-print table{width:100%;border-collapse:collapse;font-size:9.5pt}#bd-print th,#bd-print td{border:1px solid #888;padding:3px 5px;text-align:center;vertical-align:middle;white-space:normal}",
      "#bd-print,#bd-print *{-webkit-print-color-adjust:exact;print-color-adjust:exact}#bd-print th{background:#2E671F;color:#fff;text-transform:none;letter-spacing:0;font-size:9pt}#bd-print tr.tot td{font-weight:700;background:#e4efdc}#bd-print .pm{color:#555;font-size:9pt}",
      "body::before,body::after{display:none!important}#auth-out{display:none!important}@page{size:A4;margin:12mm}}"
    ].join("\n");
    document.head.appendChild(s);
  }

  function field(label, input, cls) { var l = el("label", "f" + (cls ? " " + cls : "")); l.appendChild(document.createTextNode(label)); l.appendChild(input); return l; }
  function inp(val, type, on, ph) {
    var i = el("input"); i.type = type === "n" ? "text" : (type || "text");
    if (type === "n") { i.setAttribute("inputmode", "decimal"); i.autocomplete = "off"; }
    if (ph) i.placeholder = ph;
    i.value = val == null ? "" : val; i.addEventListener("input", function () { on(i.value); }); return i;
  }
  function datalists(host) {
    Object.keys(DL).forEach(function (k) { var d = el("datalist"); d.id = "bd-dl-" + k; DL[k].forEach(function (x) { var o = el("option"); o.value = x; d.appendChild(o); }); host.appendChild(d); });
    var dm = el("datalist"); dm.id = "bd-dl-mgr"; (window.KRM_MANAGERS || []).forEach(function (x) { var o = el("option"); o.value = x; dm.appendChild(o); }); host.appendChild(dm);
  }

  function build(root) {
    css(); root.innerHTML = "";
    datalists(root);
    // список смет
    var c0 = el("section", "card"); var h0 = el("h2"); h0.appendChild(document.createTextNode("Бюджет нового объекта ")); h0.appendChild(el("span", "bd-plan", "план до начала работ")); c0.appendChild(h0);
    var sel = el("select"); sel.id = "bd-sel"; sel.setAttribute("aria-label", "Сохранённые бюджеты");
    sel.onchange = function () { pick(sel.value); drawForm(); };
    c0.appendChild(sel);
    var bar = el("div", "bd-bar");
    [["Новый бюджет", function () { B = blank(); ALL[B.id] = B; sset(LSCUR, B.id); persist(); drawForm(); }],
     ["Копия", function () { var c = JSON.parse(JSON.stringify(B)); c.id = uid(); c.name = (c.name || "Без названия") + " (копия)"; c.created = new Date().toISOString(); ALL[c.id] = c; B = c; sset(LSCUR, c.id); persist(); drawForm(); }],
     ["Удалить", function () { if (!confirm("Удалить бюджет «" + (B.name || "Без названия") + "» с этого устройства? Отменить нельзя.")) return; delete ALL[B.id]; saveAll(ALL); var k = Object.keys(ALL); pick(k.length ? k[0] : null); drawList(); drawForm(); }]
    ].forEach(function (x) { var b = el("button", "btn small", x[0]); b.type = "button"; b.onclick = x[1]; bar.appendChild(b); });
    c0.appendChild(bar);
    var sv = el("div", "hint"); sv.id = "bd-saved"; c0.appendChild(sv);
    c0.appendChild(el("div", "hint", "Бюджеты хранятся только на этом устройстве. Для передачи коллеге или на другой компьютер — «Файл бюджета» внизу страницы."));
    root.appendChild(c0);
    var f = el("div"); f.id = "bd-form"; root.appendChild(f);
    var pr = el("div"); pr.id = "bd-print"; document.body.appendChild(pr);
    built = true;
  }
  function drawList() {
    var sel = $("bd-sel"); if (!sel) return; sel.innerHTML = "";
    Object.keys(ALL).map(function (k) { return ALL[k]; }).sort(function (a, b) { return String(b.saved || b.created).localeCompare(String(a.saved || a.created)); })
      .forEach(function (x) { var o = el("option", null, (x.name || "Без названия") + (x.saved ? " · " + new Date(x.saved).toLocaleDateString("ru-RU") : "")); o.value = x.id; sel.appendChild(o); });
    sel.value = B.id;
  }

  function drawForm() {
    var f = $("bd-form"); f.innerHTML = "";
    // 1. объект
    var c1 = el("section", "card"); c1.appendChild(el("h2", null, "Объект и сроки"));
    var g = el("div", "bd-g");
    function bind(k) { return function (v) { B[k] = v; changed(); }; }
    g.appendChild(field("Название объекта", inp(B.name, "t", function (v) { B.name = v; changed(); }, "Например, снос корпуса 3, ул. …"), "w2"));
    g.appendChild(field("Заказчик", inp(B.client, "t", bind("client"))));
    g.appendChild(field("Адрес", inp(B.addr, "t", bind("addr")), "w2"));
    var rg = el("select"); [["msk", "Москва"], ["reg", "Регион"]].forEach(function (x) { var o = el("option", null, x[1]); o.value = x[0]; rg.appendChild(o); }); rg.value = B.region; rg.onchange = function () { B.region = rg.value; changed(); };
    g.appendChild(field("Расположение", rg));
    var mg = inp(B.mgr, "t", bind("mgr")); mg.setAttribute("list", "bd-dl-mgr"); g.appendChild(field("Руководитель проекта", mg));
    g.appendChild(field("Начало работ", inp(B.start, "date", bind("start"))));
    g.appendChild(field("Окончание работ", inp(B.end, "date", bind("end"))));
    var ww = el("select"); [["6", "6 (пн–сб)"], ["5", "5 (пн–пт)"], ["7", "7 (без выходных)"]].forEach(function (x) { var o = el("option", null, x[1]); o.value = x[0]; ww.appendChild(o); }); ww.value = String(B.wpw || 6); ww.onchange = function () { B.wpw = +ww.value; changed(); };
    g.appendChild(field("Рабочих дней в неделю", ww));
    g.appendChild(field("Основной объём", inp(B.mainQ, "n", bind("mainQ"), "для цены за 1 ед.")));
    var mu = inp(B.mainU, "t", bind("mainU")); mu.setAttribute("list", "bd-dl-unit"); g.appendChild(field("Ед. основного объёма", mu));
    c1.appendChild(g);
    var wdh = el("div", "hint"); wdh.id = "bd-wd"; c1.appendChild(wdh);
    c1.appendChild(el("div", "hint", "Праздничные дни не исключаются: при длинных праздниках уменьшите срок вручную."));
    f.appendChild(c1);
    // 2. разделы
    ORDER.forEach(function (s) { f.appendChild(section(s)); });
    // 3. накладные / цена
    var c3 = el("section", "card"); c3.appendChild(el("h2", null, "Накладные, резерв, цена"));
    var g3 = el("div", "bd-g");
    g3.appendChild(field("Накладные, % от прямых затрат", inp(B.oh, "n", bind("oh"))));
    g3.appendChild(field("Резерв на непредвиденные, %", inp(B.res, "n", bind("res"))));
    g3.appendChild(field("НДС, %", inp(B.vat, "n", bind("vat"))));
    g3.appendChild(field("Целевая рентабельность, %", inp(B.target, "n", bind("target"))));
    var pm = el("select"); [["works", "по ценам работ (раздел «Объёмы работ»)"], ["manual", "договорная цена вручную"]].forEach(function (x) { var o = el("option", null, x[1]); o.value = x[0]; pm.appendChild(o); }); pm.value = B.priceMode;
    var pmIn = inp(B.priceManual, "n", bind("priceManual"), "₽ без НДС"); pmIn.disabled = B.priceMode !== "manual";
    pm.onchange = function () { B.priceMode = pm.value; pmIn.disabled = pm.value !== "manual"; changed(); };
    g3.appendChild(field("Выручка считается", pm, "w2"));
    g3.appendChild(field("Договорная цена, ₽ без НДС", pmIn));
    c3.appendChild(g3);
    var nt = el("textarea"); nt.value = B.note || ""; nt.placeholder = "Допущения: режим работы, кто платит за электроэнергию, условия вывоза и т.п."; nt.addEventListener("input", function () { B.note = nt.value; changed(); });
    c3.appendChild(field("Примечания и допущения", nt));
    f.appendChild(c3);
    // 4. итог
    var c4 = el("section", "card"); c4.id = "bd-result"; f.appendChild(c4);
    // 5. действия
    var c5 = el("section", "card"); c5.appendChild(el("h2", null, "Выгрузка"));
    var b5 = el("div", "bd-bar");
    [["Скачать Excel", "primary", exportXlsx], ["Печать / PDF", "", printIt], ["Скопировать кратко", "", copyShort], ["Файл бюджета (сохранить)", "", saveFile], ["Открыть файл бюджета", "", openFile]]
      .forEach(function (x) { var b = el("button", "btn" + (x[1] ? " " + x[1] : ""), x[0]); b.type = "button"; b.onclick = x[2]; b5.appendChild(b); });
    c5.appendChild(b5);
    var m5 = el("div", "hint"); m5.id = "bd-msg"; c5.appendChild(m5);
    c5.appendChild(el("div", "hint", "Все суммы — плановые. После старта объекта факт сравнивается с этим бюджетом в «Финальном отчёте»."));
    f.appendChild(c5);
    drawList(); drawResult();
    var s = $("bd-saved"); if (s && B.saved) { s.textContent = "Сохранено " + new Date(B.saved).toLocaleString("ru-RU", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" }); s.className = "hint"; }
  }

  function section(s) {
    var D = SEC[s], c = el("section", "card"); c.id = "bd-s-" + s;
    var h = el("h2"); h.appendChild(document.createTextNode(D.t)); var cnt = el("span", null, ""); cnt.id = "bd-cnt-" + s; h.appendChild(cnt); c.appendChild(h);
    c.appendChild(el("div", "hint", D.hint));
    var list = el("div"); c.appendChild(list);
    function addRow(r, i) {
      var it = el("div", "bd-it"), g = el("div", "bd-g");
      D.f.forEach(function (fd) {
        var k = fd[0], node;
        if (fd[2] === "s") { node = el("select"); [["own", "своя"], ["rent", "аренда"]].forEach(function (x) { var o = el("option", null, x[1]); o.value = x[0]; node.appendChild(o); }); node.value = r[k] || "own"; node.onchange = function () { r[k] = node.value; changed(); }; }
        else { node = inp(r[k], fd[2] === "n" ? "n" : "t", function (v) { r[k] = v; changed(); }); if (fd[2] === "u") node.setAttribute("list", "bd-dl-unit"); if (k === "n") node.setAttribute("list", "bd-dl-" + D.dl); }
        g.appendChild(field(fd[1], node, k === "n" ? "nm" : ""));
      });
      it.appendChild(g);
      var rs = el("div", "bd-res"); var out = el("span"); out.id = "bd-r-" + s + "-" + i; rs.appendChild(out);
      var del = el("button", "btn small bd-del", "Удалить строку"); del.type = "button";
      del.onclick = function () { B[s].splice(B[s].indexOf(r), 1); redraw(); changed(); };
      rs.appendChild(del); it.appendChild(rs); list.appendChild(it);
    }
    function redraw() { list.innerHTML = ""; B[s].forEach(addRow); }
    redraw();
    var add = el("button", "btn small", "+ Добавить строку"); add.type = "button"; add.style.marginTop = "10px";
    add.onclick = function () { var r = {}; if (s === "mach") r.own = "own"; if (s === "haul") r.n = ""; B[s].push(r); redraw(); changed(); var ins = list.lastChild && list.lastChild.querySelector("input"); if (ins) ins.focus(); };
    c.appendChild(add);
    var tot = el("div", "bd-tot"); tot.id = "bd-tot-" + s; c.appendChild(tot);
    return c;
  }

  function kpi(box, l, v, cls) { var d = el("div", "kpi bd-kpi"); d.appendChild(el("small", null, l)); d.appendChild(el("b", cls || null, v)); box.appendChild(d); }

  function drawResult() {
    if (!B || !$("bd-result")) return;
    var R = calc(B);
    var wdh = $("bd-wd"); if (wdh) wdh.textContent = R.wd ? "Срок: " + R.wd.cal + " календарных дней, " + R.wd.work + " рабочих." : "";
    // строки
    ORDER.forEach(function (s) {
      var T = R.sec[s];
      T.rows.forEach(function (c, i) {
        var o = $("bd-r-" + s + "-" + i); if (!o) return; var r = B[s][i], t = [];
        if (s === "works") { t.push("Сумма: " + rub(c.sum)); if (R.wd && R.wd.work && num(r.q)) t.push("темп " + fmt(num(r.q) / R.wd.work, 1) + " " + (r.u || "ед.") + "/раб. день"); }
        if (s === "mach") t.push(fmt(c.mh, 0) + " маш.-ч · " + rub(c.sum));
        if (s === "staff") t.push(fmt(c.md, 0) + " чел.-дн · " + rub(c.sum));
        if (s === "haul") t.push(fmt(c.trips, 0) + " рейсов · " + rub(c.sum));
        if (s === "sub" || s === "inc") t.push("Сумма: " + rub(c.sum));
        o.innerHTML = ""; o.appendChild(document.createTextNode(t.join(" · ")));
      });
      var tt = $("bd-tot-" + s); if (!tt) return; tt.innerHTML = "";
      var lab = { works: "Выручка по работам, без НДС", mach: "Техника: " + fmt(T.mh, 0) + " маш.-ч", staff: "Персонал: " + fmt(T.md, 0) + " чел.-дн", haul: "Вывоз: " + fmt(T.trips, 0) + " рейсов", sub: "Субподряд и материалы", inc: "Дополнительный доход" }[s];
      tt.appendChild(el("span", null, lab)); tt.appendChild(el("b", null, rub(T.sum)));
      var cn = $("bd-cnt-" + s); if (cn) cn.textContent = B[s].length ? String(B[s].length) : "";
    });
    // итог
    var c = $("bd-result"); c.innerHTML = "";
    c.appendChild(el("h2", null, "Итог бюджета (план)"));
    var k = el("div", "kpis");
    kpi(k, "Выручка без НДС", rub(R.revenue));
    kpi(k, "Себестоимость", rub(R.cost));
    kpi(k, "Прибыль", rub(R.profit), R.profit == null ? null : (R.profit < 0 ? "bad" : "ok"));
    kpi(k, "Рентабельность", pct(R.margin), R.margin == null ? null : (R.margin < 0 || (R.tgt != null && R.margin < R.tgt) ? "bad" : "ok"));
    kpi(k, "Цена с НДС", rub(R.withVat));
    kpi(k, "Машино-часы", fmt(R.sec.mach.mh, 0));
    kpi(k, "Чел.-дни", fmt(R.sec.staff.md, 0));
    kpi(k, "Рейсов вывоза", fmt(R.sec.haul.trips, 0));
    if (R.unit != null) kpi(k, "Себестоимость за 1 " + (B.mainU || "ед."), rub(R.unit));
    if (R.unitRev != null) kpi(k, "Цена за 1 " + (B.mainU || "ед.") + " без НДС", rub(R.unitRev));
    if (R.recPrice != null) kpi(k, "Цена при целевой рент., без НДС", rub(R.recPrice));
    c.appendChild(k);
    var tw = el("div", "tablewrap"); tw.style.marginTop = "12px";
    var t = el("table", "bd-t"), hr = el("tr"); ["Статья", "Сумма, ₽", "Доля в себестоимости"].forEach(function (x) { hr.appendChild(el("th", null, x)); }); t.appendChild(hr);
    structRows(R).forEach(function (r) { var tr = el("tr", r[3] || null); tr.appendChild(el("td", null, r[0])); tr.appendChild(el("td", "n", rub(r[1]))); tr.appendChild(el("td", "n", r[2] == null ? "" : pct(r[2]))); t.appendChild(tr); });
    tw.appendChild(t); c.appendChild(tw);
    R.warn.forEach(function (w) { c.appendChild(el("div", "bd-w" + (w[0] === "bad" ? " bad" : ""), w[1])); });
    if (!R.warn.length) c.appendChild(el("div", "hint ok", "Замечаний по заполнению нет."));
  }
  function structRows(R) {
    var C = R.cost || 0, sh = function (v) { return C ? v / C : null; };
    return [
      ["Техника", R.sec.mach.sum, sh(R.sec.mach.sum)], ["Персонал", R.sec.staff.sum, sh(R.sec.staff.sum)], ["Вывоз и утилизация", R.sec.haul.sum, sh(R.sec.haul.sum)],
      ["Субподряд и материалы", R.sec.sub.sum, sh(R.sec.sub.sum)], ["Прямые затраты", R.direct, sh(R.direct), "tot"],
      ["Накладные (" + fmt(R.ohP * 100, 1) + " %)", R.overhead, sh(R.overhead)], ["Резерв (" + fmt(R.resP * 100, 1) + " %)", R.reserve, sh(R.reserve)],
      ["Себестоимость всего", R.cost, C ? 1 : null, "tot"], ["Дополнительный доход", R.extra, null], ["Выручка без НДС", R.revenue, null],
      ["Прибыль", R.profit, null, "tot"], ["НДС (" + fmt(R.vatP * 100, 1) + " %)", R.revenue != null ? R.revenue * R.vatP : null, null], ["Цена для заказчика с НДС", R.withVat, null, "tot"]
    ];
  }

  /* ---------- текст, файл, печать ---------- */
  function msg(t, bad) { var m = $("bd-msg"); if (m) { m.textContent = t; m.className = "hint" + (bad ? " bad" : " ok"); } }
  function shortText() {
    var R = calc(B), L = [];
    L.push("БЮДЖЕТ ОБЪЕКТА (ПЛАН): " + (B.name || "без названия"));
    if (B.client) L.push("Заказчик: " + B.client);
    if (B.start && B.end) L.push("Срок: " + ru(B.start) + " – " + ru(B.end) + (R.wd ? " (" + R.wd.work + " раб. дн.)" : ""));
    if (B.mgr) L.push("Руководитель проекта: " + B.mgr);
    L.push("");
    L.push("Выручка без НДС: " + rub(R.revenue));
    L.push("Себестоимость: " + rub(R.cost) + " (техника " + rub(R.sec.mach.sum) + ", персонал " + rub(R.sec.staff.sum) + ", вывоз " + rub(R.sec.haul.sum) + ", субподряд и материалы " + rub(R.sec.sub.sum) + ", накладные " + rub(R.overhead) + ", резерв " + rub(R.reserve) + ")");
    if (R.extra) L.push("Доп. доход: " + rub(R.extra));
    L.push("Прибыль: " + rub(R.profit) + " · рентабельность " + pct(R.margin));
    L.push("Цена с НДС: " + rub(R.withVat));
    L.push("Техника: " + fmt(R.sec.mach.mh, 0) + " маш.-ч · персонал: " + fmt(R.sec.staff.md, 0) + " чел.-дн · вывоз: " + fmt(R.sec.haul.trips, 0) + " рейсов");
    if (R.unit != null) L.push("Себестоимость за 1 " + B.mainU + ": " + rub(R.unit));
    if (R.warn.length) { L.push(""); L.push("ЗАМЕЧАНИЯ:"); R.warn.forEach(function (w) { L.push("• " + w[1]); }); }
    return L.join("\n");
  }
  function copyShort() {
    var t = shortText();
    try { navigator.clipboard.writeText(t).then(function () { msg("Текст скопирован — вставьте в мессенджер или письмо."); }, function () { msg("Не удалось скопировать", true); }); } catch (e) { msg("Не удалось скопировать", true); }
  }
  function fileName(ext) { return "Бюджет_" + String(B.name || "объект").replace(/[\\/:*?"<>|]+/g, " ").trim().slice(0, 60).replace(/\s+/g, "_") + "_" + new Date().toISOString().slice(0, 10) + "." + ext; }
  function download(blob, name) { var a = el("a"); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500); }
  function saveFile() { persist(true); download(new Blob([JSON.stringify({ krm: "budget", v: 1, b: B }, null, 1)], { type: "application/json" }), fileName("json")); msg("Файл бюджета скачан. Его можно открыть на другом устройстве кнопкой «Открыть файл бюджета»."); }
  function openFile() {
    var i = el("input"); i.type = "file"; i.accept = ".json,application/json";
    i.onchange = function () {
      var f = i.files && i.files[0]; if (!f) return; if (f.size > 2e6) { msg("Файл слишком большой", true); return; }
      var rd = new FileReader(); rd.onload = function () {
        try {
          var j = JSON.parse(rd.result); if (!j || j.krm !== "budget" || !j.b) throw 0;
          var nb = blank(); Object.keys(nb).forEach(function (k) { if (j.b[k] !== undefined) nb[k] = j.b[k]; });
          ORDER.forEach(function (s) { nb[s] = Array.isArray(nb[s]) ? nb[s].filter(function (r) { return r && typeof r === "object"; }).map(function (r) { var o = {}; SEC[s].f.forEach(function (fd) { if (r[fd[0]] != null) o[fd[0]] = String(r[fd[0]]).slice(0, 300); }); return o; }) : []; });
          ["name", "client", "addr", "mgr", "note", "mainU"].forEach(function (k) { nb[k] = String(nb[k] || "").slice(0, 2000); });
          nb.id = uid(); ALL[nb.id] = nb; B = nb; sset(LSCUR, nb.id); persist(); drawForm(); msg("Бюджет открыт из файла и сохранён на этом устройстве.");
        } catch (e) { msg("Это не файл бюджета КРАШМАШ или он повреждён.", true); }
      }; rd.readAsText(f);
    };
    i.click();
  }
  function printIt() {
    var R = calc(B), P = $("bd-print"); P.innerHTML = "";
    P.appendChild(el("h1", null, "Бюджет объекта (план): " + (B.name || "без названия")));
    var meta = [B.client && "Заказчик: " + B.client, B.addr && "Адрес: " + B.addr, B.mgr && "Руководитель проекта: " + B.mgr,
      (B.start && B.end) && ("Срок: " + ru(B.start) + " – " + ru(B.end) + (R.wd ? ", " + R.wd.work + " раб. дн." : "")), "Составлен: " + new Date().toLocaleDateString("ru-RU")].filter(Boolean);
    P.appendChild(el("div", "pm", meta.join(" · ")));
    function tb(title, head, rows, tot) {
      if (!rows.length) return; P.appendChild(el("h2", null, title));
      var t = el("table"), hr = el("tr"); head.forEach(function (x) { hr.appendChild(el("th", null, x)); }); t.appendChild(hr);
      rows.forEach(function (r, i) { var tr = el("tr"); [String(i + 1)].concat(r).forEach(function (x) { tr.appendChild(el("td", null, x)); }); t.appendChild(tr); });
      if (tot) { var tr = el("tr", "tot"); tot.forEach(function (x) { tr.appendChild(el("td", null, x)); }); t.appendChild(tr); }
      P.appendChild(t);
    }
    var S = R.sec;
    tb(SEC.works.t, ["№", "Работа", "Ед.", "Объём", "Цена, ₽/ед.", "Сумма, ₽"], B.works.map(function (r, i) { return [r.n || "", r.u || "", fmt(num(r.q)), fmt(num(r.p)), rub(S.works.rows[i].sum)]; }), ["", "Итого", "", "", "", rub(S.works.sum)]);
    tb(SEC.mach.t, ["№", "Техника", "Чья", "Шт", "Дней", "Маш.-ч/день", "Маш.-ч", "Ставка, ₽", "Мобилизация, ₽", "Сумма, ₽"], B.mach.map(function (r, i) { return [r.n || "", r.own === "rent" ? "аренда" : "своя", fmt(num(r.c)), fmt(num(r.d)), fmt(num(r.h)), fmt(S.mach.rows[i].mh, 0), fmt(num(r.r)), rub(num(r.mob)), rub(S.mach.rows[i].sum)]; }), ["", "Итого", "", "", "", "", fmt(S.mach.mh, 0), "", "", rub(S.mach.sum)]);
    tb(SEC.staff.t, ["№", "Должность", "Человек", "Дней", "Чел.-дн", "Ставка, ₽", "Сумма, ₽"], B.staff.map(function (r, i) { return [r.n || "", fmt(num(r.c)), fmt(num(r.d)), fmt(S.staff.rows[i].md, 0), fmt(num(r.r)), rub(S.staff.rows[i].sum)]; }), ["", "Итого", "", "", fmt(S.staff.md, 0), "", rub(S.staff.sum)]);
    tb(SEC.haul.t, ["№", "Материал", "Объём, м³", "м³ в кузове", "Рейсов", "Тариф, ₽/рейс", "Утилизация, ₽/м³", "Сумма, ₽"], B.haul.map(function (r, i) { return [r.n || "", fmt(num(r.v)), fmt(num(r.k)), fmt(S.haul.rows[i].trips, 0), fmt(num(r.tr)), fmt(num(r.ut)), rub(S.haul.rows[i].sum)]; }), ["", "Итого", "", "", fmt(S.haul.trips, 0), "", "", rub(S.haul.sum)]);
    tb(SEC.sub.t, ["№", "Наименование", "Ед.", "Кол-во", "Цена, ₽", "Сумма, ₽"], B.sub.map(function (r, i) { return [r.n || "", r.u || "", fmt(num(r.q)), fmt(num(r.p)), rub(S.sub.rows[i].sum)]; }), ["", "Итого", "", "", "", rub(S.sub.sum)]);
    tb(SEC.inc.t, ["№", "Наименование", "Ед.", "Кол-во", "Цена, ₽", "Сумма, ₽"], B.inc.map(function (r, i) { return [r.n || "", r.u || "", fmt(num(r.q)), fmt(num(r.p)), rub(S.inc.rows[i].sum)]; }), ["", "Итого", "", "", "", rub(S.inc.sum)]);
    P.appendChild(el("h2", null, "Итог"));
    var t = el("table"), hr = el("tr"); ["Статья", "Сумма", "Доля в себестоимости"].forEach(function (x) { hr.appendChild(el("th", null, x)); }); t.appendChild(hr);
    structRows(R).forEach(function (r) { var tr = el("tr", r[3] || null); tr.appendChild(el("td", null, r[0])); tr.appendChild(el("td", null, rub(r[1]))); tr.appendChild(el("td", null, r[2] == null ? "" : pct(r[2]))); t.appendChild(tr); });
    [["Рентабельность", pct(R.margin)], ["Машино-часы", fmt(S.mach.mh, 0)], ["Чел.-дни", fmt(S.staff.md, 0)], ["Рейсов вывоза", fmt(S.haul.trips, 0)]].concat(R.unit != null ? [["Себестоимость за 1 " + B.mainU, rub(R.unit)]] : [])
      .forEach(function (r) { var tr = el("tr"); tr.appendChild(el("td", null, r[0])); tr.appendChild(el("td", null, r[1])); tr.appendChild(el("td")); t.appendChild(tr); });
    P.appendChild(t);
    if (B.note) { P.appendChild(el("h2", null, "Примечания и допущения")); P.appendChild(el("div", null, B.note)); }
    if (R.warn.length) { P.appendChild(el("h2", null, "Замечания")); R.warn.forEach(function (w) { P.appendChild(el("div", null, "• " + w[1])); }); }
    P.appendChild(el("div", "pm", "Документ плановый. Подготовлен в системе «Рапорт прораба» ГК КРАШМАШ."));
    setTimeout(function () { window.print(); }, 50);
  }

  /* ---------- Excel (.xlsx) без внешних библиотек ---------- */
  var CRC = (function () { var t = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u) { var c = 0xFFFFFFFF; for (var i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(files) {
    var enc = new TextEncoder(), parts = [], cen = [], off = 0;
    function u16(v) { return [v & 255, (v >>> 8) & 255]; } function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
    files.forEach(function (f) {
      var name = enc.encode(f[0]), data = enc.encode(f[1]), crc = crc32(data);
      var lh = [].concat(u32(0x04034b50), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0));
      parts.push(new Uint8Array(lh), name, data);
      cen.push(new Uint8Array([].concat(u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), name);
      off += lh.length + name.length + data.length;
    });
    var csz = cen.reduce(function (a, x) { return a + x.length; }, 0);
    var end = new Uint8Array([].concat(u32(0x06054b50), u16(0), u16(0), u16(files.length), u16(files.length), u32(csz), u32(off), u16(0)));
    return new Blob(parts.concat(cen, [end]), { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }
  function xe(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ""); }
  function col(i) { var s = ""; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }

  // стили: 0 обычный, 1 заголовок таблицы, 2 текст, 3 число 0.00, 4 деньги, 5 итог деньги, 6 название, 7 раздел, 8 процент, 9 итог текст, 10 подпись, 11 итог число
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="3"><numFmt numFmtId="164" formatCode="#,##0.00"/><numFmt numFmtId="165" formatCode="#,##0"/><numFmt numFmtId="166" formatCode="0.0%"/></numFmts>' +
    '<fonts count="4"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="14"/><color rgb="FF2E671F"/><name val="Arial"/></font></fonts>' +
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2E671F"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE4EFDC"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FF808080"/></left><right style="thin"><color rgb="FF808080"/></right><top style="thin"><color rgb="FF808080"/></top><bottom style="thin"><color rgb="FF808080"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="12">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="165" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
    '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="165" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  function sheetBuilder() {
    var rows = [], merges = [], r = 0;
    return {
      row: function () { r++; rows.push({ n: r, c: [] }); return r; },
      cur: function () { return r; },
      // v: {s:текст} | {n:число} | {f:формула, v:значение}
      cell: function (ci, v, st) { rows[rows.length - 1].c.push({ ci: ci, v: v, st: st || 0 }); },
      merge: function (a, b) { merges.push(a + ":" + b); },
      xml: function (widths) {
        var x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
        x += '<sheetViews><sheetView workbookViewId="0" zoomScale="100"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>';
        x += "<cols>" + widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join("") + "</cols><sheetData>";
        rows.forEach(function (rw) {
          x += '<row r="' + rw.n + '">';
          rw.c.forEach(function (c) {
            var ref = col(c.ci) + rw.n, v = c.v;
            if (v == null) x += '<c r="' + ref + '" s="' + c.st + '"/>';
            else if (v.f != null) x += '<c r="' + ref + '" s="' + c.st + '"><f>' + xe(v.f) + "</f>" + (v.v != null && isFinite(v.v) ? "<v>" + v.v + "</v>" : "") + "</c>";
            else if (v.n != null) x += '<c r="' + ref + '" s="' + c.st + '"><v>' + (isFinite(v.n) ? v.n : 0) + "</v></c>";
            else x += '<c r="' + ref + '" s="' + c.st + '" t="inlineStr"><is><t xml:space="preserve">' + xe(v.s == null ? "" : v.s) + "</t></is></c>";
          });
          x += "</row>";
        });
        x += "</sheetData>";
        if (merges.length) x += '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join("") + "</mergeCells>";
        x += '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>';
        return x;
      }
    };
  }

  function exportXlsx() {
    try {
      persist(true);
      var R = calc(B), W = sheetBuilder(), NC = 10, S = function (s) { return { s: s }; }, N = function (n) { return { n: num(n) }; };
      W.row(); W.cell(0, S("Бюджет объекта (план): " + (B.name || "без названия")), 6); W.merge("A1", col(NC - 1) + "1");
      var info = [["Заказчик", B.client], ["Адрес", B.addr], ["Расположение", B.region === "reg" ? "Регион" : "Москва"], ["Руководитель проекта", B.mgr],
        ["Начало работ", ru(B.start)], ["Окончание работ", ru(B.end)], ["Рабочих дней в неделю", String(B.wpw || 6)]];
      info.forEach(function (x) { var r = W.row(); W.cell(0, S(x[0]), 9); W.merge("A" + r, "B" + r); W.cell(1, null, 9); W.cell(2, S(x[1] || ""), 2); W.merge("C" + r, "E" + r); W.cell(3, null, 2); W.cell(4, null, 2); });
      var rWd = W.row(); W.cell(0, S("Рабочих дней в сроке"), 9); W.merge("A" + rWd, "B" + rWd); W.cell(1, null, 9); W.cell(2, { n: R.wd ? R.wd.work : 0 }, 4);
      var rMq = W.row(); W.cell(0, S("Основной объём, " + (B.mainU || "ед.")), 9); W.merge("A" + rMq, "B" + rMq); W.cell(1, null, 9); W.cell(2, N(B.mainQ), 3);
      var WD = "$C$" + rWd, MQ = "$C$" + rMq, totals = {};
      function sec(key, title, head, mapRow, totCols) {
        W.row(); var r0 = W.row(); W.cell(0, S(title), 7); for (var i = 1; i < head.length; i++) W.cell(i, null, 7); W.merge("A" + r0, col(head.length - 1) + r0);
        W.row(); head.forEach(function (h, i) { W.cell(i, S(h), 1); });
        var first = W.cur() + 1, list = B[key];
        if (!list.length) { W.row(); W.cell(0, S("—"), 2); for (var j = 1; j < head.length; j++) W.cell(j, null, 2); }
        list.forEach(function (r, i) { var rn = W.row(); mapRow(r, rn, i).forEach(function (c, ci) { W.cell(ci, c[0], c[1]); }); });
        var last = W.cur(), tr = W.row(); W.cell(0, null, 9); W.cell(1, S("Итого"), 9);
        for (var k = 2; k < head.length; k++) { var tc = totCols[k]; if (tc) { var L = col(k); W.cell(k, { f: list.length ? "SUM(" + L + first + ":" + L + last + ")" : "0", v: tc }, tc === "x" ? 11 : 5); } else W.cell(k, null, 9); }
        totals[key] = { row: tr, first: first, last: last };
        return tr;
      }
      var S2 = R.sec;
      // объёмы работ
      var tW = sec("works", SEC.works.t, ["№", "Работа", "Ед.", "Объём", "Цена, ₽/ед. без НДС", "Сумма, ₽", "Темп, ед./раб. день"], function (r, rn, i) {
        return [[{ n: i + 1 }, 2], [S(r.n || ""), 2], [S(r.u || ""), 2], [N(r.q), 3], [N(r.p), 4], [{ f: "D" + rn + "*E" + rn, v: S2.works.rows[i].sum }, 4], [{ f: "IF(" + WD + ">0,D" + rn + "/" + WD + ",0)", v: R.wd && R.wd.work ? num(r.q) / R.wd.work : 0 }, 3]];
      }, { 5: S2.works.sum });
      var tM = sec("mach", SEC.mach.t, ["№", "Техника", "Чья", "Шт", "Дней", "Маш.-ч в день на 1 ед.", "Маш.-ч", "Ставка, ₽/маш.-ч", "Мобилизация, ₽", "Сумма, ₽"], function (r, rn, i) {
        return [[{ n: i + 1 }, 2], [S(r.n || ""), 2], [S(r.own === "rent" ? "аренда" : "своя"), 2], [N(r.c), 3], [N(r.d), 3], [N(r.h), 3], [{ f: "D" + rn + "*E" + rn + "*F" + rn, v: S2.mach.rows[i].mh }, 4], [N(r.r), 4], [N(r.mob), 4], [{ f: "G" + rn + "*H" + rn + "+I" + rn, v: S2.mach.rows[i].sum }, 4]];
      }, { 6: "x", 8: S2.mach.rows.reduce(function (a, x, i) { return a + num(B.mach[i].mob); }, 0), 9: S2.mach.sum });
      var tS = sec("staff", SEC.staff.t, ["№", "Должность", "Человек", "Дней", "Чел.-дн", "Ставка, ₽/чел.-дн", "Сумма, ₽"], function (r, rn, i) {
        return [[{ n: i + 1 }, 2], [S(r.n || ""), 2], [N(r.c), 3], [N(r.d), 3], [{ f: "C" + rn + "*D" + rn, v: S2.staff.rows[i].md }, 4], [N(r.r), 4], [{ f: "E" + rn + "*F" + rn, v: S2.staff.rows[i].sum }, 4]];
      }, { 4: "x", 6: S2.staff.sum });
      var tH = sec("haul", SEC.haul.t, ["№", "Материал", "Объём, м³", "м³ в кузове", "Рейсов", "Тариф, ₽/рейс", "Утилизация, ₽/м³", "Сумма, ₽"], function (r, rn, i) {
        return [[{ n: i + 1 }, 2], [S(r.n || ""), 2], [N(r.v), 3], [N(r.k), 3], [{ f: "IF(D" + rn + ">0,ROUNDUP(C" + rn + "/D" + rn + ",0),0)", v: S2.haul.rows[i].trips }, 4], [N(r.tr), 4], [N(r.ut), 4], [{ f: "E" + rn + "*F" + rn + "+C" + rn + "*G" + rn, v: S2.haul.rows[i].sum }, 4]];
      }, { 2: "x", 4: "x", 7: S2.haul.sum });
      var simple = function (key) { return function (r, rn, i) { return [[{ n: i + 1 }, 2], [S(r.n || ""), 2], [S(r.u || ""), 2], [N(r.q), 3], [N(r.p), 4], [{ f: "D" + rn + "*E" + rn, v: S2[key].rows[i].sum }, 4]]; }; };
      var tSub = sec("sub", SEC.sub.t, ["№", "Наименование", "Ед.", "Кол-во", "Цена, ₽/ед.", "Сумма, ₽"], simple("sub"), { 5: S2.sub.sum });
      var tInc = sec("inc", SEC.inc.t, ["№", "Наименование", "Ед.", "Кол-во", "Цена, ₽/ед.", "Сумма, ₽"], simple("inc"), { 5: S2.inc.sum });
      // параметры
      W.row(); var rp = W.row(); W.cell(0, S("Параметры"), 7); W.cell(1, null, 7); W.cell(2, null, 7); W.merge("A" + rp, "C" + rp);
      function par(label, val, st) { var r = W.row(); W.cell(0, S(label), 9); W.cell(1, null, 9); W.merge("A" + r, "B" + r); W.cell(2, val, st); return "$C$" + r; }
      var OH = par("Накладные, %", { n: R.ohP }, 8), RS = par("Резерв, %", { n: R.resP }, 8), VT = par("НДС, %", { n: R.vatP }, 8), TG = par("Целевая рентабельность, %", { n: R.tgt || 0 }, 8);
      var MAN = par("Договорная цена вручную, ₽ без НДС (0 — по ценам работ)", { n: B.priceMode === "manual" ? num(B.priceManual) : 0 }, 4);
      // итог
      W.row(); var ri = W.row(); W.cell(0, S("Итог бюджета (план)"), 7); W.cell(1, null, 7); W.cell(2, null, 7); W.cell(3, null, 7); W.merge("A" + ri, "D" + ri);
      var hr = W.row(); W.cell(0, S("Статья"), 1); W.cell(1, null, 1); W.merge("A" + hr, "B" + hr); W.cell(2, S("Сумма, ₽"), 1); W.cell(3, S("Доля в себестоимости"), 1);
      var ref = {};
      function line(key, label, f, v, bold, share) {
        var r = W.row(); W.cell(0, S(label), bold ? 9 : 2); W.cell(1, null, bold ? 9 : 2); W.merge("A" + r, "B" + r);
        W.cell(2, { f: f, v: v == null ? 0 : v }, bold ? 5 : 4); ref[key] = "$C$" + r;
        if (share) W.cell(3, { f: "IF(__COSTREF__>0,C" + r + "/__COSTREF__,0)", v: R.cost ? (v || 0) / R.cost : 0 }, 8); else W.cell(3, null, 2);
        return r;
      }
      var lines = [
        ["mach", "Техника", "J" + tM, S2.mach.sum, 0, 1], ["staff", "Персонал", "G" + tS, S2.staff.sum, 0, 1], ["haul", "Вывоз и утилизация", "H" + tH, S2.haul.sum, 0, 1], ["sub", "Субподряд и материалы", "F" + tSub, S2.sub.sum, 0, 1],
        ["direct", "Прямые затраты", "@mach+@staff+@haul+@sub", R.direct, 1, 1], ["oh", "Накладные", "@direct*" + OH, R.overhead, 0, 1], ["res", "Резерв", "(@direct+@oh)*" + RS, R.reserve, 0, 1],
        ["cost", "Себестоимость всего", "@direct+@oh+@res", R.cost, 1, 1], ["inc", "Дополнительный доход", "F" + tInc, R.extra, 0, 0],
        ["rev", "Выручка без НДС", "IF(" + MAN + ">0," + MAN + ",F" + tW + ")", R.revenue || 0, 0, 0], ["profit", "Прибыль", "@rev+@inc-@cost", R.profit || 0, 1, 0],
        ["margin", "Рентабельность", "IF(@rev>0,@profit/@rev,0)", R.margin || 0, 0, 0], ["vat", "НДС", "@rev*" + VT, R.revenue != null ? R.revenue * R.vatP : 0, 0, 0],
        ["wvat", "Цена для заказчика с НДС", "@rev+@vat", R.withVat || 0, 1, 0], ["rec", "Цена при целевой рентабельности, без НДС", "IF(" + TG + "<1,(@cost-@inc)/(1-" + TG + "),0)", R.recPrice || 0, 0, 0],
        ["unit", "Себестоимость за 1 " + (B.mainU || "ед."), "IF(" + MQ + ">0,@cost/" + MQ + ",0)", R.unit || 0, 0, 0],
        ["mh", "Машино-часы, всего", "G" + tM, S2.mach.mh, 0, 0], ["md", "Чел.-дни, всего", "E" + tS, S2.staff.md, 0, 0], ["tr", "Рейсов вывоза, всего", "E" + tH, S2.haul.trips, 0, 0]
      ];
      var costRow = null, pending = [];
      lines.forEach(function (L) {
        var f = L[2].replace(/@(\w+)/g, function (_, k) { return ref[k]; });
        var r = line(L[0], L[1], f, L[3], L[4], L[5]); pending.push([r, L]); if (L[0] === "cost") costRow = "$C$" + r;
      });
      // подставить ссылку на себестоимость в формулы долей и формат процента для рентабельности
      var xml = W.xml([6, 38, 14, 12, 14, 14, 14, 14, 14, 16]).split("__COSTREF__").join(costRow);
      pending.forEach(function (p) { if (p[1][0] === "margin") xml = xml.replace('<c r="C' + p[0] + '" s="4">', '<c r="C' + p[0] + '" s="8">'); });
      var notes = []; if (B.note) notes.push("Примечания: " + B.note); R.warn.forEach(function (w) { notes.push("Замечание: " + w[1]); });
      if (notes.length) {
        var add = ""; var base = W.cur();
        notes.forEach(function (n, i) { var rn = base + 2 + i; add += '<row r="' + rn + '"><c r="A' + rn + '" s="10" t="inlineStr"><is><t xml:space="preserve">' + xe(n) + "</t></is></c></row>"; });
        xml = xml.replace("</sheetData>", add + "</sheetData>");
        var mm = notes.map(function (n, i) { var rn = base + 2 + i; return '<mergeCell ref="A' + rn + ":J" + rn + '"/>'; }).join("");
        xml = xml.replace(/<mergeCells count="(\d+)">/, function (_, c) { return '<mergeCells count="' + (+c + notes.length) + '">' + mm; });
      }
      var files = [
        ["[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
        ["_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
        ["xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Бюджет" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'],
        ["xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
        ["xl/styles.xml", STYLES],
        ["xl/worksheets/sheet1.xml", xml]
      ];
      download(zip(files), fileName("xlsx"));
      msg("Файл Excel скачан. Формулы в нём живые: можно менять цены и объёмы прямо в Excel.");
    } catch (e) { msg("Не удалось сформировать Excel: " + (e && e.message || e), true); }
  }

  /* ---------- вход со страницы ---------- */
  window.KRMBudget = {
    open: function (root) {
      if (!built) { var id = sget(LSCUR); pick(id && ALL[id] ? id : (Object.keys(ALL)[0] || null)); build(root); drawForm(); }
    },
    _calc: calc, _test: function () { return { B: B, R: calc(B) }; }
  };
})();
