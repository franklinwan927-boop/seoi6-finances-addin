/* Seoi6 Finances panel logic. Loaded fresh by taskpane.html on every open. */
const OUT = { report: "打印报告", staff: "考勤分析", anom: "异常明细", daily: "每日标签" };
const OUT_NAMES = Object.values(OUT);
const OPT_KEYS = [["o1", "longShiftH"], ["o2", "shortShiftH"], ["o3", "frequentIssue"], ["o4", "streakDays"]];
const LABEL_FILL = { "问题 Problem": "#F6D5CC", "需关注 Watch": "#FBE7C2", "基本正常 Mostly OK": "#FFF7DA", "正常(有请假) OK, had leave": "#E6F0E8", "全勤 Perfect": "#D7EBDD" };
const SEV = { 3: "高 High", 2: "中 Medium", 1: "低 Low" };
const SEV_FILL = { 3: "#F6D5CC", 2: "#FBE7C2" };

const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
function say(text, ok = true) { const el = document.getElementById("msg"); el.innerHTML = text; el.className = "msg " + (ok ? "ok" : "err"); }
function colName(n) { let s = ""; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

function loadOpts() {
  let saved = {}; try { saved = JSON.parse(localStorage.getItem("seoi6opts") || "{}"); } catch (e) {}
  const o = Object.assign({}, Seoi6Analyzer.DEFAULTS, saved);
  OPT_KEYS.forEach(([id, k]) => (document.getElementById(id).value = o[k]));
}
function readOpts() {
  const o = {}; OPT_KEYS.forEach(([id, k]) => { const v = Number(document.getElementById(id).value); if (v > 0) o[k] = v; });
  try { localStorage.setItem("seoi6opts", JSON.stringify(o)); } catch (e) {}
  return Object.assign({}, Seoi6Analyzer.DEFAULTS, o);
}

async function writeSheet(ctx, name, rows, widths, after) {
  const sheets = ctx.workbook.worksheets;
  const old = sheets.getItemOrNullObject(name); await ctx.sync();
  if (!old.isNullObject) { old.delete(); await ctx.sync(); }
  const s = sheets.add(name);
  const w = Math.max(...rows.map(r => r.length));
  rows = rows.map(r => r.concat(Array(w - r.length).fill("")));
  s.getRange(`A1:${colName(w - 1)}${rows.length}`).values = rows;
  widths.forEach((px, i) => (s.getRange(`${colName(i)}:${colName(i)}`).format.columnWidth = px));
  if (after) after(s, rows);
  await ctx.sync();
  return s;
}

async function run() {
  const btn = document.getElementById("go"); btn.disabled = true; btn.textContent = "分析中… Analyzing…";
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets; ws.load("items/name"); const active = ws.getActiveWorksheet(); active.load("name"); await ctx.sync();
      const inputs = ws.items.filter(s => !OUT_NAMES.includes(s.name));
      if (!inputs.length) { say("没有可分析的工作表。No sheet to analyze.", false); return; }
      const ranges = inputs.map(s => { const r = s.getUsedRangeOrNullObject(true); r.load("values"); return [s.name, r]; });
      await ctx.sync();
      const sheets = {}; ranges.forEach(([n, r]) => { if (!r.isNullObject) sheets[n] = r.values; });

      const res = Seoi6Analyzer.analyzeWorkbook(sheets, active.name, readOpts());
      if (res.error) { say(esc(res.error), false); return; }

      // ---- 考勤分析: one row per staff member ----
      const count = l => res.persons.filter(p => p.label === l).length;
      const HEAD = 5;
      const staffRows = [
        ["钉钉考勤分析 Attendance analysis"],
        [`统计期间 Period: ${res.period || "—"}    数据来源 Source: ${res.sheet}    员工 Staff: ${res.persons.length}`],
        [`问题 Problem: ${count("问题 Problem")}    需关注 Watch: ${count("需关注 Watch")}    基本正常 Mostly OK: ${count("基本正常 Mostly OK")}    正常(有请假): ${count("正常(有请假) OK, had leave")}    全勤 Perfect: ${count("全勤 Perfect")}`],
        [""],
        ["评级 Label", "姓名 Name", "部门 Dept", "出勤天数 Days", "工时(小时) Hours", "加班(小时) Overtime h", "迟到 Late", "迟到分钟 Late min", "严重迟到 Very late", "早退 Early", "早退分钟 Early min", "缺卡 Missed punch", "旷工 Absent", "请假 Leave", "补卡 Corrections", "外勤 Off-site", "最长连续上班 Max days in a row", "说明 Notes"],
      ];
      for (const p of res.persons) staffRows.push([p.label, p.name, p.dept, p.days, Math.round(p.hours * 10) / 10, Math.round(p.overtimeH * 100) / 100, p.late, Math.round(p.lateMin), p.serious, p.early, Math.round(p.earlyMin), p.missing, p.absent, p.leave, p.makeup, p.field, p.longestStreak || "", p.why]);
      await writeSheet(ctx, OUT.staff, staffRows, [130, 90, 100, 60, 70, 70, 50, 60, 60, 50, 60, 60, 50, 50, 50, 50, 80, 260], s => {
        s.getRange("A1").format.font.size = 16; s.getRange("A1").format.font.bold = true;
        const h = s.getRange(`A${HEAD}:R${HEAD}`); h.format.font.bold = true; h.format.fill.color = "#E9D8C6"; h.format.wrapText = true;
        res.persons.forEach((p, i) => { const f = LABEL_FILL[p.label]; if (f) s.getRange(`A${HEAD + 1 + i}:B${HEAD + 1 + i}`).format.fill.color = f; });
        s.freezePanes.freezeRows(HEAD);
      });

      // ---- 异常明细: anomalies, most serious first ----
      const aRows = [["严重度 Severity", "姓名 Name", "日期 Date", "类型 Type", "详情 Detail"]];
      for (const a of res.anomalies) aRows.push([SEV[a.sev], a.name, a.date, a.type, a.detail]);
      if (aRows.length === 1) aRows.push(["—", "", "", "没有发现异常 No anomalies found", ""]);
      await writeSheet(ctx, OUT.anom, aRows, [80, 90, 90, 230, 380], s => {
        const h = s.getRange("A1:E1"); h.format.font.bold = true; h.format.fill.color = "#E9D8C6";
        res.anomalies.forEach((a, i) => { if (SEV_FILL[a.sev]) s.getRange(`A${i + 2}`).format.fill.color = SEV_FILL[a.sev]; });
        s.freezePanes.freezeRows(1);
      });

      // ---- 每日标签: one row per person per day ----
      const dRows = [["姓名 Name", "部门 Dept", "日期 Date", "上班 In", "下班 Out", "工时 Hours", "标签 Label", "钉钉原始结果 DingTalk result"]];
      for (const d of res.days) dRows.push([d.name, d.dept, d.date, d.inT, d.outT, d.hours, d.label, d.note]);
      await writeSheet(ctx, OUT.daily, dRows, [90, 100, 90, 55, 55, 55, 230, 330], s => {
        const h = s.getRange("A1:H1"); h.format.font.bold = true; h.format.fill.color = "#E9D8C6";
        res.days.forEach((d, i) => {
          const c = /^旷工/.test(d.label) ? "#F6D5CC" : /^(缺卡|严重迟到|迟到|早退)/.test(d.label) ? "#FBE7C2" : null;
          if (c) s.getRange(`G${i + 2}`).format.fill.color = c;
        });
        s.freezePanes.freezeRows(1);
      });

      await buildReport(ctx, res, readOpts());
      ctx.workbook.worksheets.getItem(OUT.report).activate();
      await ctx.sync();
      show(res);
      say(`✓ 分析完成：${res.persons.length} 位员工，${res.anomalies.length} 条异常。Done: ${res.persons.length} staff, ${res.anomalies.length} anomalies.`);
    });
  } catch (e) { console.error(e); say("出错了 Something went wrong: " + esc(e.message), false); }
  finally { btn.disabled = false; btn.textContent = "一键分析考勤 Analyze attendance"; }
}

// ---------- printable one-page-wide report for management ----------
const shortLabel = l => l.split(" ")[0].replace("正常(有请假)", "正常(请假)");
function groupAnoms(res, minSev) {
  const g = new Map();
  for (const a of res.anomalies.filter(a => a.sev >= minSev)) {
    const k = a.name + "|" + a.type; if (!g.has(k)) g.set(k, { name: a.name, type: a.type.split(" ")[0], sev: a.sev, n: 0, dates: [], detail: a.detail });
    const x = g.get(k); x.n++; if (/^\d{4}-/.test(a.date)) x.dates.push(a.date.slice(5)); x.sev = Math.max(x.sev, a.sev);
  }
  return [...g.values()].sort((a, b) => b.sev - a.sev || b.n - a.n);
}
function advice(p, res, o) {
  if (/离职/.test(p.name)) return "已离职：核对最终考勤与工资即可";
  const out = [];
  if (p.absent) out.push(`旷工 ${p.absent} 次：约谈本人，按公司制度处理`);
  if (p.missing >= o.frequentIssue) out.push(`缺卡 ${p.missing} 次：核实是否实际出勤，提醒按时打卡`);
  else if (p.missing) out.push(`缺卡 ${p.missing} 次：提醒按时打卡`);
  if (p.serious) out.push(`严重迟到 ${p.serious} 次：书面提醒`);
  if (p.late >= o.frequentIssue) out.push(`迟到 ${p.late} 次（共 ${Math.round(p.lateMin)} 分钟）：口头/书面警告`);
  if (p.early >= o.frequentIssue) out.push(`早退 ${p.early} 次：核实原因`);
  if (p.makeup >= o.frequentIssue) out.push(`补卡 ${p.makeup} 次：核查补卡理由`);
  if ((p.longestStreak || 0) >= o.streakDays) out.push(`连续上班 ${p.longestStreak} 天：安排休息`);
  if (res.anomalies.some(a => a.name === p.name && /前一天/.test(a.type))) out.push("有一天工时被算得过长：请财务核对");
  if (res.anomalies.some(a => a.name === p.name && /共用手机/.test(a.type))) out.push("与他人共用手机打卡：核查是否代打卡");
  return out.join("\n") || "偶有小问题，留意即可";
}

async function buildReport(ctx, res, o) {
  const W = 11, L = colName(W - 1);
  // merged cells can't auto-fit their height, so estimate lines from text length (CJK ≈ 1 char per 13px)
  const lines = (t, perLine) => String(t).split("\n").reduce((n, seg) => n + Math.max(1, Math.ceil([...seg].length / perLine)), 0);
  const rows = [], ops = []; // ops: {r, kind, ...}
  const blank = () => Array(W).fill("");
  const add = (cells, op) => { const r = blank(); cells.forEach((v, i) => (r[i] = v)); rows.push(r); if (op) ops.push(Object.assign({ r: rows.length }, op)); return rows.length; };
  const n = l => res.persons.filter(p => p.label === l).length;
  const sum = k => res.persons.reduce((t, p) => t + (p[k] || 0), 0);
  const today = new Date(); const ymd = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;

  add(["员工考勤月报"], { kind: "title" });
  add([`统计期间：${res.period || "—"}　　　数据来源：钉钉考勤（${res.sheet}）　　　制表日期：${ymd}`], { kind: "sub" });
  add([""]);
  // overview
  add(["一、本月概况"], { kind: "h" });
  add(["员工人数", "", "问题", "需关注", "基本正常", "正常/全勤", "", "旷工(次)", "缺卡(次)", "迟到(次)", "加班(小时)"], { kind: "th" });
  add([res.persons.length, "", n("问题 Problem"), n("需关注 Watch"), n("基本正常 Mostly OK"), n("全勤 Perfect") + n("正常(有请假) OK, had leave"), "", sum("absent"), sum("missing"), sum("late") + sum("serious"), Math.round(sum("overtimeH"))], { kind: "big" });
  add([""]);
  // people to act on
  const act = res.persons.filter(p => /问题|需关注/.test(p.label));
  add([`二、需要跟进的员工（${act.length} 人）`], { kind: "h" });
  add(["姓名", "部门", "评级", "主要问题", "", "", "建议处理", "", "", "", ""], { kind: "th", merge: [[3, 5], [6, 10]] });
  for (const p of act) { const adv = advice(p, res, o); add([p.name, p.dept, shortLabel(p.label), p.why, "", "", adv, "", "", "", ""], { kind: "td", merge: [[3, 5], [6, 10]], fill: LABEL_FILL[p.label], wrap: true, lines: Math.max(lines(p.why, 15), lines(adv, 34), lines(p.name, 6)) }); }
  if (!act.length) add(["本月没有需要跟进的员工。"], { kind: "td", merge: [[0, 10]] });
  add([""]);
  // key anomalies
  const g = groupAnoms(res, 2).slice(0, 15);
  add(["三、重点异常"], { kind: "h" });
  add(["姓名", "", "异常类型", "", "次数", "日期", "", "", "", "", ""], { kind: "th", merge: [[0, 1], [2, 3], [5, 10]] });
  for (const a of g) { const d = a.dates.length ? a.dates.join("、") : a.detail; add([a.name, "", a.type, "", a.n, d, "", "", "", "", ""], { kind: "td", merge: [[0, 1], [2, 3], [5, 10]], fill: a.sev >= 3 ? "#F6D5CC" : null, wrap: true, lines: lines(d, 40), center: [4] }); }
  if (!g.length) add(["本月没有重点异常。"], { kind: "td", merge: [[0, 10]] });
  add([""]);
  // everyone
  add(["四、全体员工一览"], { kind: "h" });
  add(["姓名", "部门", "评级", "出勤(天)", "工时(小时)", "加班(小时)", "迟到", "早退", "缺卡", "旷工", "请假"], { kind: "th" });
  for (const p of res.persons) add([p.name, p.dept, shortLabel(p.label), p.days, Math.round(p.hours), Math.round(p.overtimeH * 10) / 10, p.late + p.serious, p.early, p.missing, p.absent, p.leave], { kind: "td", fillA: LABEL_FILL[p.label], num: true });
  add([""]);
  add(["说明：问题 = 有旷工或迟到/早退/缺卡合计较多；需关注 = 有一些迟到/早退/缺卡或严重迟到；基本正常 = 偶尔 1–2 次；正常/全勤 = 无异常。详细记录见“异常明细”“每日标签”工作表。"], { kind: "note", merge: [[0, 10]] });
  add([""]);
  add(["制表：", "", "", "", "审核：", "", "", "", "批准：", "", ""], { kind: "sign" });

  const s = await writeSheet(ctx, OUT.report, rows, [80, 100, 62, 62, 70, 70, 90, 90, 90, 90, 90]);
  s.showGridlines = false;
  const all = s.getRange(`A1:${L}${rows.length}`); all.format.font.name = "PingFang SC"; all.format.font.size = 10; all.format.verticalAlignment = "Center";
  const box = rg => ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"].forEach(e => { const b = rg.format.borders.getItem(e); b.style = "Continuous"; b.color = "#BFAF9C"; });
  for (const op of ops) {
    const R = s.getRange(`A${op.r}:${L}${op.r}`);
    if (op.merge) op.merge.forEach(([a, b]) => s.getRange(`${colName(a)}${op.r}:${colName(b)}${op.r}`).merge(false));
    switch (op.kind) {
      case "title": s.getRange(`A${op.r}:${L}${op.r}`).merge(false); R.format.font.size = 20; R.format.font.bold = true; R.format.horizontalAlignment = "Center"; R.format.rowHeight = 34; break;
      case "sub": s.getRange(`A${op.r}:${L}${op.r}`).merge(false); R.format.horizontalAlignment = "Center"; R.format.font.color = "#6B5D50"; break;
      case "h": s.getRange(`A${op.r}:${L}${op.r}`).merge(false); R.format.font.size = 13; R.format.font.bold = true; R.format.font.color = "#7A4520"; R.format.rowHeight = 24; break;
      case "th": R.format.font.bold = true; R.format.fill.color = "#E9D8C6"; R.format.horizontalAlignment = "Center"; R.format.wrapText = true; box(R); break;
      case "big": R.format.font.size = 16; R.format.font.bold = true; R.format.horizontalAlignment = "Center"; R.format.rowHeight = 28; box(R);
        s.getRange(`C${op.r}`).format.font.color = "#B4472B"; s.getRange(`D${op.r}`).format.font.color = "#B7791F"; s.getRange(`F${op.r}`).format.font.color = "#2F7D4F"; break;
      case "td": box(R); if (op.wrap) R.format.wrapText = true; if (op.lines) R.format.rowHeight = Math.max(18, op.lines * 15 + 4); if (op.fill) s.getRange(`C${op.r}`).format.fill.color = op.fill; if (op.fillA) s.getRange(`C${op.r}`).format.fill.color = op.fillA;
        if (op.num) s.getRange(`D${op.r}:${L}${op.r}`).format.horizontalAlignment = "Center";
        (op.center || []).forEach(ci => (s.getRange(`${colName(ci)}${op.r}`).format.horizontalAlignment = "Center")); break;
      case "note": R.format.wrapText = true; R.format.font.size = 9; R.format.font.color = "#6B5D50"; R.format.rowHeight = 30; break;
      case "sign": R.format.font.size = 11; R.format.rowHeight = 30; R.format.verticalAlignment = "Bottom"; break;
    }
  }
  // overview header row has blank spacer columns (B and G): hide their borders' look by merging
  const ov = ops.find(o => o.kind === "big").r;
  [ov - 1, ov].forEach(r => { s.getRange(`A${r}:B${r}`).merge(false); });
  await ctx.sync();
  // print setup: A4 landscape, one page wide, centered, page numbers
  try {
    if (Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
      const pl = s.pageLayout;
      pl.orientation = Excel.PageOrientation.landscape;
      pl.paperSize = Excel.PaperType.a4;
      pl.centerHorizontally = true;
      pl.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 };
      pl.leftMargin = 36; pl.rightMargin = 36; pl.topMargin = 40; pl.bottomMargin = 40;
      pl.setPrintArea(`A1:${L}${rows.length}`);
      pl.headersFooters.defaultForAllPages.centerFooter = "第 &P 页，共 &N 页";
    }
  } catch (e) { console.warn("page setup skipped", e); }
  await ctx.sync();
}

function show(res) {
  document.getElementById("out").style.display = "block";
  document.getElementById("period").textContent = `${res.period || ""} · ${res.sheet}`;
  const n = l => res.persons.filter(p => p.label === l).length;
  document.getElementById("chips").innerHTML = [
    ["r", n("问题 Problem"), "问题 Problem"], ["a", n("需关注 Watch"), "需关注 Watch"],
    ["", n("基本正常 Mostly OK"), "基本正常 Mostly OK"], ["g", n("全勤 Perfect") + n("正常(有请假) OK, had leave"), "正常/全勤 OK"],
  ].map(([c, v, t]) => `<div class="chip ${c}"><b>${v}</b><span>${t}</span></div>`).join("");
  // group by person + type so one person's 14 missed punches show as one line
  const g = new Map();
  for (const a of res.anomalies.filter(a => a.sev >= 2)) {
    const k = a.name + "|" + a.type; if (!g.has(k)) g.set(k, { ...a, n: 0, dates: [] });
    const x = g.get(k); x.n++; if (/^\d{4}-/.test(a.date)) x.dates.push(a.date.slice(5));
  }
  const top = [...g.values()].sort((a, b) => b.sev - a.sev || b.n - a.n).slice(0, 12);
  document.getElementById("top").innerHTML = top.length
    ? top.map(a => `<li class="s${a.sev}"><b>${esc(a.name)}</b> · ${esc(a.type)}${a.n > 1 ? ` ×${a.n}` : ""}<small>${a.dates.length ? esc(a.dates.slice(0, 6).join("、")) + (a.dates.length > 6 ? "…" : "") : esc(a.date + " " + a.detail)}</small></li>`).join("")
    : `<li>没有严重异常 No serious issues 👍</li>`;
}

async function goto(name) {
  try { await Excel.run(async ctx => { ctx.workbook.worksheets.getItem(name).activate(); await ctx.sync(); }); }
  catch (e) { say("请先按“一键分析” Run the analysis first.", false); }
}

Office.onReady(() => {
  loadOpts();
  document.getElementById("go").onclick = run;
  document.querySelectorAll("[data-go]").forEach(b => (b.onclick = () => goto(b.dataset.go)));
});
