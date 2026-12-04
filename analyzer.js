/* Seoi6 Finances — DingTalk (钉钉) attendance analyzer.
 * Pure functions: give it a 2-D array of cell values (as Excel's range.values returns),
 * get back per-person summaries, per-day records and anomalies.
 * Works with: 每日统计 (one row per person per day), 月度汇总 (one row per person,
 * optional per-day columns), and 原始记录 / 打卡记录 (one row per punch).
 */
(function (root) {
  "use strict";

  const DEFAULTS = { longShiftH: 12, shortShiftH: 3, frequentIssue: 3, streakDays: 10 };

  // ---------- small helpers ----------
  const str = v => (v === null || v === undefined ? "" : String(v)).trim();
  const has = (s, ...keys) => keys.some(k => s.includes(k));
  const pad = n => String(n).padStart(2, "0");

  // Excel serial (days since 1899-12-30) -> {y,m,d}
  function serialToYMD(s) {
    const ms = Math.round((s - 25569) * 86400) * 1000; const d = new Date(ms);
    return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() };
  }
  // returns "YYYY-MM-DD" or "" ; accepts serials, "2024-11-01", "24-11-01 星期五", "2024/11/1", "11月1日"
  function parseDate(v, fallbackYM) {
    if (typeof v === "number" && v > 20000 && v < 80000) { const t = serialToYMD(Math.floor(v)); return `${t.y}-${pad(t.m)}-${pad(t.d)}`; }
    const s = str(v); if (!s) return "";
    let m = s.match(/(\d{2,4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
    if (m) { let y = +m[1]; if (y < 100) y += 2000; return `${y}-${pad(+m[2])}-${pad(+m[3])}`; }
    m = s.match(/(\d{1,2})月(\d{1,2})日?/);
    if (m && fallbackYM) return `${fallbackYM.y}-${pad(+m[1])}-${pad(+m[2])}`;
    return "";
  }
  // returns minutes since midnight or null; accepts fraction-of-day numbers, "08:59", "08:59:12", "2024-11-01 08:59", "次日 01:10"
  function parseTime(v) {
    if (typeof v === "number" && v >= 0) { const f = v % 1; if (f === 0 && v !== 0) return null; return Math.round(f * 1440) % 1440 + (v >= 1 && v < 2 ? 1440 : 0) * 0; }
    const s = str(v); const m = s.match(/(\d{1,2}):(\d{2})/); if (!m) return null;
    let min = +m[1] * 60 + +m[2]; if (has(s, "次日")) min += 1440; if (has(s, "昨日", "前日")) min -= 1440; return min;
  }
  const fmtMin = m => (m === null || m === undefined ? "" : `${pad(Math.floor((m % 1440) / 60))}:${pad(m % 60)}`);

  // ---------- classify one DingTalk result text ----------
  // e.g. "正常", "迟到8分钟", "严重迟到", "早退12分钟", "缺卡", "旷工", "上班缺卡,下班正常", "外勤", "补卡审批通过", "年假", "休息"
  function classify(text) {
    const t = str(text); const out = { unscheduled: 0, late: 0, lateMin: 0, serious: 0, early: 0, earlyMin: 0, missing: 0, absent: 0, leave: 0, rest: 0, makeup: 0, field: 0, ok: 0, trip: 0 };
    if (!t) return out;
    if (has(t, "旷工")) out.absent = 1;
    if (has(t, "严重迟到")) out.serious = 1;
    const lm = t.match(/迟到\s*(\d+)\s*(分钟|小时)?/); if (has(t, "未排班")) out.unscheduled = 1; if (has(t, "迟到") && !has(t, "旷工迟到") && !has(t, "严重迟到")) { out.late = 1; if (lm) out.lateMin = +lm[1] * (lm[2] === "小时" ? 60 : 1); }
    if (has(t, "旷工迟到")) { out.absent = 1; }
    const em = t.match(/早退\s*(\d+)\s*(分钟|小时)?/); if (has(t, "早退")) { out.early = 1; if (em) out.earlyMin = +em[1] * (em[2] === "小时" ? 60 : 1); }
    out.missing = (t.match(/缺卡|未打卡/g) || []).length;
    if (has(t, "请假", "年假", "病假", "事假", "调休", "婚假", "产假", "丧假", "陪产假", "育儿假")) out.leave = 1;
    if (has(t, "出差")) out.trip = 1;
    if (has(t, "休息")) out.rest = 1;
    if (has(t, "补卡")) out.makeup = 1;
    if (has(t, "外勤")) out.field = 1;
    if (has(t, "正常")) out.ok = 1;
    return out;
  }

  // ---------- header detection ----------
  function findHeader(values) {
    const maxScan = Math.min(values.length, 15);
    for (let r = 0; r < maxScan; r++) {
      const row = values[r].map(str);
      const nameCol = row.findIndex(c => c === "姓名" || c === "员工姓名" || c === "名字" || /^name$/i.test(c) || c === "Name 姓名");
      if (nameCol >= 0) {
        // two-level header: following rows where the name column is blank
        let end = r; while (end + 1 < values.length && end - r < 2 && !str(values[end + 1][nameCol]) && values[end + 1].some(c => str(c))) end++;
        const width = Math.max(...values.slice(r, end + 1).map(x => x.length));
        const labels = [];
        let carry = "";
        for (let c = 0; c < width; c++) {
          const top = str(values[r][c]);
          if (top) carry = top; else if (end === r) carry = "";
          const parts = [];
          const sub = [];
          for (let rr = r + 1; rr <= end; rr++) { const x = str(values[rr][c]); if (x) sub.push(x); }
          if (top) parts.push(top); else if (sub.length && carry) parts.push(carry);
          parts.push(...sub);
          labels.push(parts.join("|"));
        }
        // title lines above header might hold the period
        const title = values.slice(0, r).map(x => x.map(str).join(" ")).join(" ");
        return { headerRow: r, dataStart: end + 1, nameCol, labels, title };
      }
    }
    return null;
  }

  function colFinder(labels) {
    const L = labels.map(l => l.replace(/\s/g, ""));
    return {
      exact: (...names) => L.findIndex(l => names.includes(l) || names.includes(l.split("|").pop())),
      find: (pred) => L.findIndex(pred),
      all: (pred) => L.map((l, i) => (pred(l) ? i : -1)).filter(i => i >= 0),
      L,
    };
  }

  // ---------- main ----------
  function analyze(values, opts) {
    opts = Object.assign({}, DEFAULTS, opts || {});
    const h = findHeader(values);
    if (!h) return { error: "找不到“姓名”这一列。请打开钉钉导出的考勤表再分析。 Couldn't find a 姓名 (Name) column — open the DingTalk attendance export and try again." };
    const F = colFinder(h.labels);
    const rows = values.slice(h.dataStart).filter(r => str(r[h.nameCol]) && !/^(合计|总计|小计)$/.test(str(r[h.nameCol])));
    const periodYM = (() => { const m = h.title.match(/(\d{4})[-/.年](\d{1,2})/); return m ? { y: +m[1], m: +m[2] } : null; })();

    const c = {
      dept: F.find(l => /^部门/.test(l)),
      group: F.find(l => /^考勤组/.test(l)),
      id: F.find(l => /^(工号|UserId|员工ID)/i.test(l)),
      date: F.find(l => /^(日期|考勤日期|打卡日期|工作日)$/.test(l) || /^(日期|考勤日期)\|/.test(l)),
      shift: F.find(l => /^班次/.test(l) || l === "考勤班次"),
      workMin: F.find(l => /^工作时长/.test(l)),
      overtime: F.find(l => /加班/.test(l) && /(时长|小时|分钟)/.test(l) && !/审批单/.test(l)),
      punchTime: F.all(l => /打卡时间/.test(l)),
      punchResult: F.all(l => /打卡结果/.test(l) || l === "考勤结果"),
      approval: F.find(l => /关联的审批单|审批单/.test(l) && !/加班/.test(l)),
      lateMinCol: F.find(l => l === "迟到时长"), seriousMinCol: F.find(l => l === "严重迟到时长"), earlyMinCol: F.find(l => l === "早退时长"),
    };
    const onTimes = c.punchTime.filter(i => /上班/.test(F.L[i]));
    const offTimes = c.punchTime.filter(i => /下班/.test(F.L[i]));

    let mode;
    if (c.date >= 0 && (onTimes.length || offTimes.length || c.punchResult.length)) mode = "daily";
    else if (c.date >= 0 && c.punchTime.length) mode = "raw";
    else if (c.date < 0 && c.punchTime.length === 1 && rows.some(r => parseDate(r[c.punchTime[0]]))) mode = "raw";
    else mode = "monthly";

    const days = []; // {name, dept, date, label, flags, inMin, outMin, hours, note}
    const persons = new Map();
    const P = (name, dept) => {
      if (!persons.has(name)) persons.set(name, { name, dept: dept || "", days: 0, hours: 0, late: 0, lateMin: 0, serious: 0, early: 0, earlyMin: 0, missing: 0, absent: 0, leave: 0, makeup: 0, overtimeDays: 0, overtimeH: 0, rest: 0, field: 0, fromSummary: false });
      const p = persons.get(name); if (dept && !p.dept) p.dept = dept; return p;
    };
    const anomalies = [];
    const A = (name, date, sev, type, detail) => anomalies.push({ name, date, sev, type, detail });

    function dayLabel(k) {
      if (k.absent) return "旷工 Absent";
      if (k.missing) return "缺卡 Missed punch";
      if (k.serious) return "严重迟到 Very late";
      if (k.late && k.early) return "迟到+早退 Late & left early";
      if (k.late) return "迟到 Late";
      if (k.early) return "早退 Left early";
      if (k.leave) return "请假 Leave";
      if (k.trip) return "出差 Business trip";
      if (k.rest) return "休息 Rest";
      if (k.unscheduled) return "未排班 Not scheduled";
      return "正常 OK";
    }
    function addDay(name, dept, date, k, inMin, outMin, hours, note) {
      const p = P(name, dept);
      const worked = !k.absent && !k.rest && !k.leave && !k.unscheduled && (inMin !== null || outMin !== null || k.ok || k.late || k.early || k.missing || k.field || hours > 0);
      if (worked) p.days++;
      if (hours > 0) p.hours += hours;
      p.late += k.late; p.lateMin += k.lateMin; p.serious += k.serious; p.early += k.early; p.earlyMin += k.earlyMin;
      p.missing += k.missing; p.absent += k.absent; p.leave += k.leave; p.makeup += k.makeup; p.rest += k.rest; p.field += k.field;
      let label = dayLabel(k);
      if (hours >= opts.longShiftH) { label += " · 超长班 Long shift"; A(name, date, hours >= opts.longShiftH + 2 ? 2 : 1, "超长班 Long shift", `${hours.toFixed(1)} 小时 hours`); }
      if (k.field) label += " · 外勤 Off-site punch";
      if (k.makeup) label += " · 补卡 Punch corrected";
      if (outMin !== null && (outMin >= 1440 || outMin < 300) || inMin !== null && inMin >= 0 && inMin < 300) A(name, date, 1, "深夜/凌晨打卡 Late-night punch", `${fmtMin(inMin)} – ${fmtMin(outMin)}`);
      else if (hours > 0 && hours < opts.shortShiftH && !k.absent) A(name, date, 1, "工时过短 Very short day", `${hours.toFixed(1)} 小时 hours`);
      if (k.absent) A(name, date, 3, "旷工 Absent", note || "");
      if (k.missing) A(name, date, 2, "缺卡 Missed punch", note || "");
      if (k.serious) A(name, date, 2, "严重迟到 Very late", note || "");
      days.push({ name, dept, date, label, inT: fmtMin(inMin), outT: fmtMin(outMin), hours: hours > 0 ? Math.round(hours * 100) / 100 : "", note: note || "", worked });
    }

    if (mode === "daily") {
      for (const r of rows) {
        const name = str(r[h.nameCol]); const dept = c.dept >= 0 ? str(r[c.dept]) : "";
        const date = parseDate(r[c.date], periodYM) || str(r[c.date]);
        const texts = c.punchResult.map(i => str(r[i])).filter(Boolean);
        const k = classify(texts.join(" "));
        const shiftTxt = c.shift >= 0 ? str(r[c.shift]) : "";
        if (has(shiftTxt, "休息") && !texts.length) k.rest = 1;
        if (has(shiftTxt, "未排班") && !texts.length) k.unscheduled = 1;
        const nv = i => (i >= 0 ? Number(r[i]) || 0 : 0);
        if (k.late || k.serious) k.lateMin = nv(c.lateMinCol) + nv(c.seriousMinCol) || k.lateMin;
        if (k.early) k.earlyMin = nv(c.earlyMinCol) || k.earlyMin;
        const ins = onTimes.map(i => parseTime(r[i])).filter(x => x !== null);
        const outs = offTimes.map(i => parseTime(r[i])).filter(x => x !== null);
        const inMin = ins.length ? Math.min(...ins) : null; let outMin = outs.length ? Math.max(...outs) : null;
        // missing punch from blank times when DingTalk gave no result text
        if (!texts.length && !k.rest && !k.unscheduled) { const blanks = onTimes.concat(offTimes).filter(i => !str(r[i])).length; if (blanks && (ins.length || outs.length)) k.missing = blanks; if (!ins.length && !outs.length && !shiftTxt) k.rest = 1; }
        // count each "缺卡" result cell once (classify counted occurrences in the joined text)
        let hours = 0;
        if (c.workMin >= 0 && r[c.workMin] !== "" && !isNaN(Number(r[c.workMin]))) { const v = Number(r[c.workMin]); hours = /分钟/.test(F.L[c.workMin]) || v > 24 ? v / 60 : v; }
        else if (inMin !== null && outMin !== null) { if (outMin < inMin) outMin += 1440; hours = (outMin - inMin) / 60; }
        let oh = 0;
        if (c.overtime >= 0 && Number(r[c.overtime]) > 0) { const v = Number(r[c.overtime]); oh = /分钟/.test(F.L[c.overtime]) || v > 24 ? v / 60 : v; }
        else if (c.approval >= 0) { for (const m of str(r[c.approval]).matchAll(/加班[^加]*?(\d+(?:\.\d+)?)\s*小时/g)) oh += +m[1]; }
        if (oh > 0) { const pp = P(name, dept); pp.overtimeH += oh; pp.overtimeDays++; }
        if (onTimes.some(i => /昨日|前日/.test(str(r[i])))) A(name, date, 2, "上班卡记到前一天 Clock-in taken from the night before", `上班 ${onTimes.map(i => str(r[i])).filter(Boolean).join(" ")} → 工时被算成 ${hours.toFixed(1)} 小时，可能忘记打卡 (likely a forgotten punch)`);
        const note = [texts.join("，"), c.approval >= 0 ? str(r[c.approval]) : ""].filter(Boolean).join(" · ");
        addDay(name, dept, date, k, inMin, outMin, hours, note);
      }
    } else if (mode === "raw") {
      const tcol = c.punchTime[0]; const groups = new Map();
      for (const r of rows) {
        const name = str(r[h.nameCol]); const dept = c.dept >= 0 ? str(r[c.dept]) : "";
        const date = c.date >= 0 ? parseDate(r[c.date], periodYM) : parseDate(r[tcol], periodYM);
        const t = parseTime(r[tcol]); if (!date) continue;
        const key = name + "\u0000" + date; if (!groups.has(key)) groups.set(key, { name, dept, date, times: [] });
        if (t !== null) groups.get(key).times.push(t);
      }
      for (const g of groups.values()) {
        g.times.sort((a, b) => a - b); const k = classify("");
        let hours = 0; const inMin = g.times.length ? g.times[0] : null, outMin = g.times.length > 1 ? g.times[g.times.length - 1] : null;
        if (g.times.length === 1) k.missing = 1; else if (g.times.length > 1) { hours = (outMin - inMin) / 60; k.ok = 1; }
        addDay(g.name, g.dept, g.date, k, inMin, outMin, hours, `${g.times.length} 次打卡 punches`);
      }
    } else {
      // monthly summary: counts per person + optional per-day columns
      const num = i => (i >= 0 ? Number(String(rows.__r[i]).replace(/[^\d.\-]/g, "")) || 0 : 0);
      const ix = {
        days: F.find(l => /^出勤天数/.test(l)), should: F.find(l => /^应出勤/.test(l)), rest: F.find(l => /^休息天数/.test(l)),
        work: F.find(l => /^工作时长/.test(l)),
        late: F.find(l => /^迟到次数/.test(l) || /^迟到\|次数/.test(l)), lateMin: F.find(l => /^迟到时长/.test(l) || /^迟到\|时长/.test(l)),
        serious: F.find(l => /^严重迟到次数/.test(l) || /^严重迟到\|次数/.test(l)),
        absentLate: F.find(l => /^旷工迟到(次数|天数)/.test(l) || /^旷工迟到\|/.test(l)),
        early: F.find(l => /^早退次数/.test(l) || /^早退\|次数/.test(l)), earlyMin: F.find(l => /^早退时长/.test(l) || /^早退\|时长/.test(l)),
        missIn: F.find(l => /上班缺卡/.test(l)), missOut: F.find(l => /下班缺卡/.test(l)), missAny: F.find(l => /^缺卡次数/.test(l)),
        absent: F.find(l => /^旷工天数/.test(l) || /^旷工\|天数/.test(l)),
        makeup: F.find(l => /补卡/.test(l)),
        overtime: F.find(l => /加班/.test(l) && /(时长|小时|总计)/.test(l)),
        leave: F.all(l => /(请假|年假|病假|事假|调休)/.test(l) && !/审批/.test(l)),
      };
      // per-day columns: label is a day number like "1", "1|五", "01 星期五", "11-01", or date
      const dayCols = [];
      const grp = F.all(l => /^考勤结果\|/.test(l));
      if (grp.length >= 20) { const ym = periodYM || { y: 0, m: 0 }; grp.forEach((i, n) => dayCols.push({ i, date: periodYM ? `${ym.y}-${pad(ym.m)}-${pad(n + 1)}` : `第${n + 1}日 Day ${n + 1}` })); }
      else F.L.forEach((l, i) => {
        const last = l.split("|"); const first = last[0];
        let m = first.match(/^(\d{1,2})(星期.|周.|[一二三四五六日])?$/) || (last[1] && first.match(/^(\d{1,2})$/));
        if (!m) { const m2 = l.match(/^(\d{1,2})[-/](\d{1,2})/); if (m2) { dayCols.push({ i, date: periodYM ? `${periodYM.y}-${pad(+m2[1])}-${pad(+m2[2])}` : `${pad(+m2[1])}-${pad(+m2[2])}` }); return; } }
        if (m && i > h.nameCol && +m[1] >= 1 && +m[1] <= 31) dayCols.push({ i, date: periodYM ? `${periodYM.y}-${pad(periodYM.m)}-${pad(+m[1])}` : `第${+m[1]}日 Day ${+m[1]}` });
      });
      for (const r of rows) {
        rows.__r = r;
        const name = str(r[h.nameCol]); const dept = c.dept >= 0 ? str(r[c.dept]) : "";
        const p = P(name, dept); p.fromSummary = true;
        if (dayCols.length) {
          for (const dc of dayCols) {
            const t = str(r[dc.i]); if (!t) continue;
            const k = classify(t); if (!k.rest && !k.leave && !k.absent && !k.trip && !k.late && !k.early && !k.missing && !k.serious && !k.ok && !k.field && !/\d{1,2}:\d{2}/.test(t)) continue;
            const times = (t.match(/\d{1,2}:\d{2}/g) || []).map(parseTime); let hours = 0;
            if (times.length > 1) { let a = Math.min(...times), b = Math.max(...times); hours = (b - a) / 60; }
            addDay(name, dept, dc.date, k, times.length ? Math.min(...times) : null, times.length > 1 ? Math.max(...times) : null, hours, t);
          }
        }
        // summary columns override day-derived counts when present (they're DingTalk's official numbers)
        const set = (key, v) => { if (v !== null) p[key] = v; };
        const g = i => (i >= 0 && str(r[i]) !== "" ? Number(String(r[i]).replace(/[^\d.\-]/g, "")) || 0 : null);
        set("days", g(ix.days)); set("late", g(ix.late)); set("lateMin", g(ix.lateMin)); set("serious", g(ix.serious));
        set("early", g(ix.early)); set("earlyMin", g(ix.earlyMin)); set("makeup", g(ix.makeup));
        const mi = g(ix.missIn), mo = g(ix.missOut), ma = g(ix.missAny); if (mi !== null || mo !== null) p.missing = (mi || 0) + (mo || 0); else set("missing", ma);
        const ab = g(ix.absent), al = g(ix.absentLate); if (ab !== null || al !== null) p.absent = (ab || 0) + (al || 0);
        const w = g(ix.work); if (w !== null) p.hours = /分钟/.test(F.L[ix.work]) || w > 400 ? w / 60 : w;
        const ot = g(ix.overtime); if (ot !== null) p.overtimeH = /分钟/.test(F.L[ix.overtime]) ? ot / 60 : ot;
        if (ix.leave.length) { const lv = ix.leave.map(g).reduce((a, b) => a + (b || 0), 0); if (lv) p.leave = lv; }
        if (!dayCols.length) {
          if (p.absent) A(name, "本月 Month", 3, "旷工 Absent", `${p.absent} 天/次 days`);
          if (p.missing) A(name, "本月 Month", 2, "缺卡 Missed punch", `${p.missing} 次 times`);
          if (p.serious) A(name, "本月 Month", 2, "严重迟到 Very late", `${p.serious} 次 times`);
        }
      }
      delete rows.__r;
    }

    // ---------- patterns across the month ----------
    const list = [...persons.values()];
    for (const p of list) {
      if (p.late >= opts.frequentIssue) A(p.name, "本月 Month", 2, "经常迟到 Often late", `${p.late} 次，共 ${Math.round(p.lateMin)} 分钟 times, ${Math.round(p.lateMin)} min total`);
      if (p.early >= opts.frequentIssue) A(p.name, "本月 Month", 2, "经常早退 Often leaves early", `${p.early} 次 times`);
      if (p.field >= opts.frequentIssue) A(p.name, "本月 Month", 1, "外勤打卡多 Often punched away from the shop", `${p.field} 次 times`);
      if (p.makeup >= opts.frequentIssue) A(p.name, "本月 Month", 1, "补卡多 Many punch corrections", `${p.makeup} 次 times`);
      // longest run of consecutive working days
      const worked = [...new Set(days.filter(d => d.name === p.name && d.worked && /^\d{4}-\d{2}-\d{2}$/.test(d.date)).map(d => d.date))].sort();
      let run = 0, best = 0, prev = null;
      for (const d of worked) { const t = Date.parse(d); run = prev !== null && t - prev === 86400000 ? run + 1 : 1; best = Math.max(best, run); prev = t; }
      p.longestStreak = best;
      if (best >= opts.streakDays) A(p.name, "本月 Month", 1, "连续上班 No day off", `连续 ${best} 天 ${best} days in a row`);
    }
    // hours far from the team (only when we have hours for most people)
    const hrs = list.map(p => p.hours).filter(x => x > 0).sort((a, b) => a - b);
    if (hrs.length >= 3) {
      const med = hrs[Math.floor(hrs.length / 2)];
      for (const p of list) {
        if (p.hours > med * 1.4) A(p.name, "本月 Month", 1, "工时偏高 Hours well above team", `${p.hours.toFixed(1)} h vs median ${med.toFixed(1)} h`);
        else if (p.hours > 0 && p.hours < med * 0.6) A(p.name, "本月 Month", 1, "工时偏低 Hours well below team", `${p.hours.toFixed(1)} h vs median ${med.toFixed(1)} h`);
      }
    }
    // identical punch times on many days (possible proxy punching)
    for (const p of list) {
      const ins = days.filter(d => d.name === p.name && d.inT).map(d => d.inT);
      const freq = {}; ins.forEach(t => (freq[t] = (freq[t] || 0) + 1));
      const top = Object.entries(freq).sort((a, b) => b[1] - a[1])[0];
      if (top && ins.length >= 8 && top[1] / ins.length >= 0.6) A(p.name, "本月 Month", 1, "打卡时间过于一致 Same punch time almost every day", `${top[1]}/${ins.length} 天都是 ${top[0]}`);
    }

    // ---------- label each person ----------
    for (const p of list) {
      const issues = p.late + p.early + p.missing + p.serious;
      let label, why = [];
      if (p.absent) why.push(`旷工 ${p.absent}`);
      if (p.late) why.push(`迟到 ${p.late}`);
      if (p.serious) why.push(`严重迟到 ${p.serious}`);
      if (p.early) why.push(`早退 ${p.early}`);
      if (p.missing) why.push(`缺卡 ${p.missing}`);
      if (p.makeup) why.push(`补卡 ${p.makeup}`);
      if (p.leave) why.push(`请假 ${p.leave}`);
      if (p.absent > 0 || issues >= opts.frequentIssue * 2) label = "问题 Problem";
      else if (issues >= opts.frequentIssue || p.serious > 0 || p.makeup >= opts.frequentIssue) label = "需关注 Watch";
      else if (issues > 0) label = "基本正常 Mostly OK";
      else if (p.leave > 0) label = "正常(有请假) OK, had leave";
      else label = "全勤 Perfect";
      p.label = label; p.why = why.join("，") || "无异常 No issues";
    }
    const order = { "问题 Problem": 0, "需关注 Watch": 1, "基本正常 Mostly OK": 2, "正常(有请假) OK, had leave": 3, "全勤 Perfect": 4 };
    list.sort((a, b) => order[a.label] - order[b.label] || a.name.localeCompare(b.name, "zh"));
    anomalies.sort((a, b) => b.sev - a.sev || a.name.localeCompare(b.name, "zh") || String(a.date).localeCompare(String(b.date)));

    const period = (() => { const ds = days.map(d => d.date).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort(); if (ds.length) return `${ds[0]} ~ ${ds[ds.length - 1]}`; const m = h.title.match(/\d{4}[-/.]\d{1,2}[-/.]\d{1,2}.{0,4}\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/); return m ? m[0] : ""; })();
    return { mode, period, persons: list, days, anomalies, columns: h.labels };
  }

  // Pick the best sheet in a DingTalk workbook and add cross-sheet checks.
  // sheets: { [sheetName]: values[][] }, active: name of the active sheet
  function analyzeWorkbook(sheets, active, opts) {
    const names = Object.keys(sheets);
    const pick = names.find(n => /每日统计|每日汇总/.test(n)) || names.find(n => /月度汇总/.test(n)) || names.find(n => /原始记录/.test(n)) || active || names[0];
    const res = analyze(sheets[pick], opts);
    if (res.error) { if (pick !== active && sheets[active]) { const r2 = analyze(sheets[active], opts); if (!r2.error) { r2.sheet = active; return r2; } } return res; }
    res.sheet = pick;
    // same phone used by several people (possible proxy punching), from 原始记录's 打卡设备
    const raw = names.find(n => /原始记录/.test(n));
    if (raw) {
      const h = findHeader(sheets[raw]);
      if (h) {
        const dc = h.labels.findIndex(l => /打卡设备/.test(l));
        if (dc >= 0) {
          const dev = new Map();
          for (const r of sheets[raw].slice(h.dataStart)) { const d = str(r[dc]); const n = str(r[h.nameCol]); if (!n || !/_[0-9a-f]{8,}/i.test(d)) continue; if (!dev.has(d)) dev.set(d, new Set()); dev.get(d).add(n); }
          for (const [, set] of dev) if (set.size > 1) { const who = [...set].join("、"); for (const n of set) res.anomalies.unshift({ name: n, date: "本月 Month", sev: 3, type: "共用手机打卡 Same phone as another staff member", detail: `同一台手机 same phone: ${who}` }); }
        }
      }
    }
    return res;
  }

  const api = { analyzeWorkbook, analyze, classify, parseDate, parseTime, findHeader, DEFAULTS };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.Seoi6Analyzer = api;
})(typeof self !== "undefined" ? self : this);
