<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>PSG Industrial Institute  — Attendance Register</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  :root{
    --steel-950:#12181f;
    --steel-900:#1b232c;
    --steel-800:#26313c;
    --steel-700:#374553;
    --steel-600:#57697b;
    --steel-300:#aab8c4;
    --steel-100:#e7ecf0;
    --paper:#f4f2ec;
    --amber:#e0982b;
    --amber-dim:#8a5f21;
    --green:#4f9d69;
    --red:#c15b4a;
    --mono: 'JetBrains Mono', 'Courier New', monospace;
    --sans: 'Inter', -apple-system, 'Segoe UI', sans-serif;
  }
  *{box-sizing:border-box;}
  body{
    margin:0;
    background:
      repeating-linear-gradient(45deg, rgba(255,255,255,0.015) 0 2px, transparent 2px 8px),
      var(--steel-950);
    color:var(--steel-100);
    font-family:var(--sans);
    padding:0 0 60px 0;
  }
  .header{
    background:linear-gradient(180deg,var(--steel-900),var(--steel-950));
    border-bottom:3px solid var(--amber);
    padding:22px 28px 18px;
    position:relative;
  }
  .header::before{
    content:"";
    position:absolute; left:0; top:0; bottom:0; width:6px;
    background:repeating-linear-gradient(45deg, var(--amber) 0 6px, var(--steel-950) 6px 12px);
  }
  .eyebrow{
    font-family:var(--mono);
    font-size:11px;
    letter-spacing:3px;
    color:var(--amber);
    text-transform:uppercase;
    margin-bottom:6px;
  }
  h1{
    margin:0;
    font-size:26px;
    letter-spacing:0.5px;
    font-weight:800;
    color:var(--steel-100);
  }
  .sub{
    color:var(--steel-300);
    font-size:13px;
    margin-top:6px;
    font-family:var(--mono);
  }
  .toolbar{
    display:flex;
    flex-wrap:wrap;
    gap:14px;
    align-items:flex-end;
    padding:18px 28px;
    background:var(--steel-900);
    border-bottom:1px solid var(--steel-700);
  }
  .field{ display:flex; flex-direction:column; gap:4px; }
  .field label{
    font-family:var(--mono);
    font-size:10px;
    letter-spacing:1.5px;
    text-transform:uppercase;
    color:var(--steel-300);
  }
  .field input[type=date]{
    background:var(--steel-800);
    border:1px solid var(--steel-600);
    color:var(--steel-100);
    padding:8px 10px;
    border-radius:3px;
    font-family:var(--mono);
    font-size:13px;
  }
  .weekbar{
    display:flex; gap:0; border:1px solid var(--steel-600); border-radius:3px; overflow:hidden;
  }
  .weekbar button{
    background:var(--steel-800);
    color:var(--steel-300);
    border:none;
    border-right:1px solid var(--steel-600);
    padding:8px 14px;
    font-family:var(--mono);
    font-size:12px;
    cursor:pointer;
  }
  .weekbar button:last-child{border-right:none;}
  .weekbar button.active{background:var(--amber); color:var(--steel-950); font-weight:700;}
  .weekbar button:hover:not(.active){background:var(--steel-700); color:var(--steel-100);}
  .spacer{flex:1;}
  .btn{
    font-family:var(--mono);
    font-size:12px;
    letter-spacing:0.5px;
    padding:10px 18px;
    border-radius:3px;
    border:1px solid var(--steel-600);
    background:var(--steel-800);
    color:var(--steel-100);
    cursor:pointer;
    transition:all .15s;
  }
  .btn:hover{ border-color:var(--amber); color:var(--amber); }
  .btn.primary{ background:var(--amber); color:var(--steel-950); border-color:var(--amber); font-weight:700; }
  .btn.primary:hover{ background:#f0a838; color:var(--steel-950); }
  .status{
    font-family:var(--mono); font-size:11px; color:var(--steel-300);
    padding:0 28px; margin-top:8px; min-height:16px;
  }
  .status.saved{color:var(--green);}

  .board{ padding:20px 28px; }
  .legend{
    display:flex; gap:18px; font-family:var(--mono); font-size:11px; color:var(--steel-300);
    margin-bottom:12px;
  }
  .legend span{display:flex; align-items:center; gap:6px;}
  .swatch{width:11px;height:11px;border-radius:2px;display:inline-block;}
  .sw-p{background:var(--green);}
  .sw-a{background:var(--red);}
  .sw-u{background:var(--steel-700);}

  table{
    width:100%;
    border-collapse:collapse;
    background:var(--steel-900);
    border:1px solid var(--steel-700);
  }
  thead th{
    background:var(--steel-800);
    color:var(--amber);
    font-family:var(--mono);
    font-size:11px;
    letter-spacing:1px;
    text-transform:uppercase;
    padding:10px 8px;
    border-bottom:2px solid var(--amber-dim);
    position:sticky; top:0;
  }
  thead th.day{ text-align:center; width:64px; cursor:pointer; }
  thead th.day:hover{ color:#f0a838; }
  thead th.day .dname{ display:block; }
  thead th.day .ddate{ display:block; font-size:9px; color:var(--steel-300); letter-spacing:0.5px; margin-top:2px; text-transform:none; }
  .weekbar button .ddate{ display:block; font-size:9px; color:var(--steel-600); margin-top:2px; }
  .weekbar button.active .ddate{ color:var(--steel-950); }
  tbody td{
    padding:8px;
    border-bottom:1px solid var(--steel-800);
    font-size:13px;
  }
  tbody tr:hover{ background:rgba(224,152,43,0.05); }
  td.roll{ font-family:var(--mono); color:var(--steel-300); font-size:12px; white-space:nowrap; }
  td.sno{ font-family:var(--mono); color:var(--steel-600); font-size:12px; text-align:right; width:34px; }
  td.name{ color:var(--steel-100); }
  td.day{ text-align:center; padding:6px; }

  .mark{
    width:30px; height:30px;
    border-radius:4px;
    border:1px solid var(--steel-600);
    background:var(--steel-800);
    color:var(--steel-300);
    font-family:var(--mono);
    font-weight:700;
    font-size:12px;
    cursor:pointer;
    user-select:none;
    display:inline-flex; align-items:center; justify-content:center;
    transition:all .12s;
  }
  .mark:hover{ border-color:var(--amber); }
  .mark.present{ background:var(--green); border-color:var(--green); color:#0e1a12; }
  .mark.absent{ background:var(--red); border-color:var(--red); color:#1f0e0a; }

  tfoot td{
    font-family:var(--mono);
    font-size:11px;
    color:var(--steel-300);
    padding:10px 8px;
    background:var(--steel-800);
    border-top:2px solid var(--amber-dim);
  }
  .foot-count{ text-align:center; font-weight:700; }
  .foot-count.p{color:var(--green);}
  .foot-count.a{color:var(--red);}

  .footer-actions{
    display:flex; justify-content:flex-end; gap:10px; margin-top:14px;
  }

  @media (max-width:700px){
    .header, .toolbar, .board{ padding-left:14px; padding-right:14px; }
    .mark{width:26px;height:26px;}
    thead th.day{width:44px;}
  }
</style>
</head>
<body>

<div class="header">
  <div class="eyebrow">Training Department · Attendance Register</div>
  <h1>PSG Industrial Institute</h1>
  <div class="sub">BE (SW) Electrical &amp; Electronics Engineering — Semester 9 — 55 Students</div>
</div>

<div class="toolbar">
  <div class="field">
    <label>Start Date</label>
    <input type="date" id="weekStart">
  </div>
  <div class="field">
    <label>Marking Day</label>
    <div class="weekbar" id="dayTabs"></div>
  </div>
  <div class="spacer"></div>
  <button class="btn" id="markAllPresent">Mark all present</button>
  <button class="btn" id="clearDay">Clear day</button>
  <button class="btn primary" id="saveBtn">Save week</button>
  <button class="btn primary" id="exportBtn">Export to Excel</button>
</div>
<div class="status" id="statusMsg"></div>

<div class="board">
  <div class="legend">
    <span><i class="swatch sw-p"></i> Present</span>
    <span><i class="swatch sw-a"></i> Absent</span>
    <span><i class="swatch sw-u"></i> Not marked</span>
  </div>

  <table>
    <thead>
      <tr id="headRow">
        <th style="width:34px;">#</th>
        <th style="width:90px;">Roll No</th>
        <th style="text-align:left;">Name</th>
        <th class="day" data-day="Mon"><span class="dname">Mon</span><span class="ddate"></span></th>
        <th class="day" data-day="Tue"><span class="dname">Tue</span><span class="ddate"></span></th>
        <th class="day" data-day="Wed"><span class="dname">Wed</span><span class="ddate"></span></th>
        <th class="day" data-day="Thu"><span class="dname">Thu</span><span class="ddate"></span></th>
        <th class="day" data-day="Fri"><span class="dname">Fri</span><span class="ddate"></span></th>
      </tr>
    </thead>
    <tbody id="rosterBody"></tbody>
    <tfoot>
      <tr id="footRow">
        <td colspan="3">Daily totals</td>
        <td class="day" data-foot="Mon"></td>
        <td class="day" data-foot="Tue"></td>
        <td class="day" data-foot="Wed"></td>
        <td class="day" data-foot="Thu"></td>
        <td class="day" data-foot="Fri"></td>
      </tr>
    </tfoot>
  </table>

  <div class="footer-actions">
    <button class="btn" id="resetBtn">Reset all saved data</button>
  </div>
</div>

<script>
const students = [
["22E601","ADHAVAN J"],["22E602","ANUSHRI K"],["22E603","AVINASH T"],["22E605","DHARANI P"],
["22E606","DHIVAKAR V"],["22E607","GANNADHEESH RAJ K J"],["22E608","GURUPRIYAN K T"],["22E609","JASWANT S"],
["22E610","JEEVITH K"],["22E612","K DHARSHINI"],["22E613","KARTHIK VIGRAM S"],["22E614","KAVIKA B"],
["22E615","KAVINBARATH G"],["22E616","KAVINRAJ K"],["22E617","KAVIYA P"],["22E619","LAKSHMI PRIYADARSHINI R"],
["22E620","MIDHUNAHARSHINI S"],["22E621","MOHAMMED SHOAIB S T"],["22E622","MUGILAN S S"],
["22E623","MUTHUMANIMAYABUSHANAM P"],["22E624","NANDHAKUMAR J"],["22E625","NARUMUGAI S"],
["22E626","NAVEENA M"],["22E628","NISHA BRISHILLA S"],["22E629","PRABHU SANKAR P"],
["22E630","RAJENDRA PRASAD M"],["22E631","RISHIKESAVAN R"],["22E632","SHAKTHI VEL N"],
["22E633","SHALIN A"],["22E634","SHAMYUKTHA M"],["22E636","SHIVANI S"],["22E637","SHREE SABARISH G"],
["22E638","SREESHAN ABIMANYU A P S"],["22E639","SRIKANTH V"],["22E640","SRIVARSHAN I"],
["22E641","SUWETHA J"],["22E642","THIRULOKESWAR P"],["22E643","VANATHI D"],["22E644","VARSHINI S"],
["22E645","VIGNESH E"],["22E646","VINOTHKUMAR N K K"],["22E647","VISHNUPRIYA K"],["23E901","ABISHEK K"],
["23E902","DILEEP KUMAR E"],["23E903","GOKUL B"],["23E905","RAM PRASANTH J"],["23E906","TAMILARASU A"],
["23E907","UMA SHANKAR K"],["23E908","VIGNESH KUMAR S"],["23E909","VIVIN VEERA M"],["23E910","WERWIN S"],
["23E911","RASHEED AHAMED ABBASI A"],["23E913","SANJEEV BABU R"],["23E914","SHREENIDHI M V"],
["21E623","NITHILA E P"]
];

const DAYS = ["Mon","Tue","Wed","Thu","Fri"];
let currentDay = "Mon";
let weekKey = null; // "attendance:YYYY-MM-DD"
// data[rollNo] = { Mon: 'P'|'A'|undefined, ... }
let data = {};
let dirty = false;

const $ = id => document.getElementById(id);

function mondayOf(dateStr){
  // Use the date the user picked as-is (day 1 of the 5-day span),
  // rather than forcing it to snap to the nearest Monday.
  return dateStr;
}

function initDayTabs(){
  const wrap = $("dayTabs");
  wrap.innerHTML = "";
  DAYS.forEach(d=>{
    const b = document.createElement("button");
    b.dataset.day = d;
    b.innerHTML = `<span class="dname">${d}</span><span class="ddate"></span>`;
    if(d === currentDay) b.classList.add("active");
    b.onclick = () => { currentDay = d; refreshDayTabs(); };
    wrap.appendChild(b);
  });
}

function dateForDay(mondayStr, dayAbbrev){
  const idx = DAYS.indexOf(dayAbbrev);
  const d = new Date(mondayStr + "T00:00:00");
  d.setDate(d.getDate() + idx);
  return d;
}

function fmtShort(d){
  return d.toLocaleDateString(undefined, { day: "2-digit", month: "short" });
}

function updateDayDates(mondayStr){
  DAYS.forEach(d=>{
    const dt = dateForDay(mondayStr, d);
    const label = fmtShort(dt);
    const weekdayName = dt.toLocaleDateString(undefined, { weekday: "short" });
    const th = document.querySelector(`thead th.day[data-day="${d}"]`);
    if(th){
      th.querySelector(".dname").textContent = weekdayName;
      th.querySelector(".ddate").textContent = label;
    }
    const tb = document.querySelector(`#dayTabs button[data-day="${d}"]`);
    if(tb){
      tb.querySelector(".dname").textContent = weekdayName;
      tb.querySelector(".ddate").textContent = label;
    }
  });
}
function refreshDayTabs(){
  document.querySelectorAll("#dayTabs button").forEach(b=>{
    b.classList.toggle("active", b.dataset.day === currentDay);
  });
}

function buildRoster(){
  const tbody = $("rosterBody");
  tbody.innerHTML = "";
  students.forEach((s, i) => {
    const [roll, name] = s;
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="sno">${i+1}</td>
      <td class="roll">${roll}</td>
      <td class="name">${name}</td>
      ${DAYS.map(d => `<td class="day"><div class="mark" data-roll="${roll}" data-day="${d}">—</div></td>`).join("")}
    `;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll(".mark").forEach(el=>{
    el.addEventListener("click", () => {
      const roll = el.dataset.roll, day = el.dataset.day;
      cycleMark(roll, day);
    });
  });
}

function cycleMark(roll, day){
  if(!data[roll]) data[roll] = {};
  const cur = data[roll][day];
  let next;
  if(cur === "P") next = "A";
  else if(cur === "A") next = undefined;
  else next = "P";
  if(next === undefined) delete data[roll][day];
  else data[roll][day] = next;
  dirty = true;
  renderMarks();
  setStatus("Unsaved changes — click \"Save week\" to persist.", false);
}

function renderMarks(){
  document.querySelectorAll(".mark").forEach(el=>{
    const roll = el.dataset.roll, day = el.dataset.day;
    const v = data[roll] && data[roll][day];
    el.classList.remove("present","absent");
    if(v === "P"){ el.classList.add("present"); el.textContent = "P"; }
    else if(v === "A"){ el.classList.add("absent"); el.textContent = "A"; }
    else { el.textContent = "—"; }
  });
  DAYS.forEach(d=>{
    let p=0,a=0;
    students.forEach(([roll])=>{
      const v = data[roll] && data[roll][d];
      if(v==="P") p++; else if(v==="A") a++;
    });
    const cell = document.querySelector(`[data-foot="${d}"]`);
    cell.innerHTML = `<span class="foot-count p">${p}P</span> / <span class="foot-count a">${a}A</span>`;
  });
}

function setStatus(msg, saved){
  const el = $("statusMsg");
  el.textContent = msg;
  el.classList.toggle("saved", !!saved);
}

async function loadWeek(dateStr){
  const monday = mondayOf(dateStr);
  weekKey = "attendance:" + monday;
  updateDayDates(monday);
  data = {};
  setStatus("Loading…", false);
  try{
    const res = await window.storage.get(weekKey, false);
    if(res && res.value){
      data = JSON.parse(res.value);
    }
    setStatus("Loaded saved data for week of " + mondayOf(dateStr) + ".", true);
  }catch(e){
    setStatus("No saved data yet for this week — start marking attendance.", false);
  }
  dirty = false;
  renderMarks();
}

async function saveWeek(){
  if(!weekKey) return;
  try{
    const result = await window.storage.set(weekKey, JSON.stringify(data), false);
    if(result){
      dirty = false;
      setStatus("Saved — week of " + weekKey.replace("attendance:","") + " (" + new Date().toLocaleTimeString() + ")", true);
    } else {
      setStatus("Save failed — please try again.", false);
    }
  }catch(e){
    setStatus("Save error: " + e.message, false);
  }
}

function exportExcel(){
  const monday = weekKey ? weekKey.replace("attendance:","") : todayMonday();
  const dayHeaders = DAYS.map(d => {
    const dt = dateForDay(monday, d);
    const weekdayName = dt.toLocaleDateString(undefined, { weekday: "short" });
    return weekdayName + " " + fmtShort(dt);
  });
  const wsData = [];
  wsData.push(["PSG Industrial Institute — Training Department"]);
  wsData.push(["BE (SW) Electrical & Electronics Engineering — Semester 9"]);
  wsData.push(["Week starting", monday]);
  wsData.push([]);
  wsData.push(["S.No","Roll No","Name", ...dayHeaders]);
  students.forEach(([roll,name], i)=>{
    const row = [i+1, roll, name];
    DAYS.forEach(d => {
      const v = data[roll] && data[roll][d];
      row.push(v === "P" ? "Present" : v === "A" ? "Absent" : "");
    });
    wsData.push(row);
  });
  wsData.push([]);
  wsData.push(["","","Present count", ...DAYS.map(d=>students.filter(([roll])=>data[roll]&&data[roll][d]==="P").length)]);
  wsData.push(["","","Absent count", ...DAYS.map(d=>students.filter(([roll])=>data[roll]&&data[roll][d]==="A").length)]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(wsData);
  ws['!cols'] = [{wch:6},{wch:12},{wch:28},{wch:10},{wch:10},{wch:10},{wch:10},{wch:10}];
  XLSX.utils.book_append_sheet(wb, ws, "Attendance");

  const fname = "PSG_Attendance_" + (weekKey ? weekKey.replace("attendance:","") : "week") + ".xlsx";
  XLSX.writeFile(wb, fname);
  setStatus("Exported " + fname, true);
}

function todayMonday(){
  const t = new Date();
  return mondayOf(t.toISOString().slice(0,10));
}

// wire up
$("weekStart").value = "2026-08-17";
initDayTabs();
buildRoster();
loadWeek("2026-08-17");

$("weekStart").addEventListener("change", (e)=>{
  loadWeek(e.target.value);
});

$("markAllPresent").addEventListener("click", ()=>{
  students.forEach(([roll])=>{
    if(!data[roll]) data[roll] = {};
    data[roll][currentDay] = "P";
  });
  dirty = true;
  renderMarks();
  setStatus("All marked present for " + currentDay + " — unsaved.", false);
});

$("clearDay").addEventListener("click", ()=>{
  students.forEach(([roll])=>{
    if(data[roll]) delete data[roll][currentDay];
  });
  dirty = true;
  renderMarks();
  setStatus("Cleared marks for " + currentDay + " — unsaved.", false);
});

$("saveBtn").addEventListener("click", saveWeek);
$("exportBtn").addEventListener("click", exportExcel);

$("resetBtn").addEventListener("click", async ()=>{
  if(!confirm("Clear all marks for the currently loaded week? This cannot be undone.")) return;
  data = {};
  dirty = true;
  renderMarks();
  await saveWeek();
});

document.querySelectorAll("thead th.day").forEach(th=>{
  th.addEventListener("click", ()=>{
    currentDay = th.dataset.day;
    refreshDayTabs();
  });
});

window.addEventListener("beforeunload", (e)=>{
  if(dirty){
    e.preventDefault();
    e.returnValue = "";
  }
});
</script>
</body>
</html>
