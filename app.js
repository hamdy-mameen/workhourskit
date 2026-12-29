const $ = (id) => document.getElementById(id);

function minutesFromTime(value) {
  if (!value || !/^\d{2}:\d{2}$/.test(value)) return null;
  const [hours, minutes] = value.split(":").map(Number);
  return hours * 60 + minutes;
}

$("hours-form").addEventListener("submit", (event) => {
  event.preventDefault();
  const start = minutesFromTime($("start-time").value);
  const end = minutesFromTime($("end-time").value);
  const breakMinutes = Number($("break-minutes").value);
  const result = $("hours-result");
  if (start === null || end === null || !Number.isFinite(breakMinutes) || breakMinutes < 0) {
    result.textContent = "Please enter valid times and a non-negative break.";
    return;
  }
  let duration = end - start;
  if (duration <= 0) duration += 24 * 60;
  const worked = duration - breakMinutes;
  if (worked < 0) {
    result.textContent = "Break time cannot be longer than the shift.";
    return;
  }
  const h = Math.floor(worked / 60);
  const m = worked % 60;
  result.innerHTML = `<strong>${(worked / 60).toFixed(2)} hours</strong>${h} hr ${m} min of working time`;
});

$("overtime-form").addEventListener("submit", (event) => {
  event.preventDefault();
  const rate = Number($("hourly-rate").value);
  const hours = Number($("overtime-hours").value);
  const multiplier = Number($("overtime-multiplier").value);
  const currency = ($("currency-code").value.trim().toUpperCase() || "USD").slice(0, 3);
  const result = $("overtime-result");
  if (![rate, hours, multiplier].every(Number.isFinite) || rate < 0 || hours < 0 || multiplier < 1) {
    result.textContent = "Enter valid non-negative values and a multiplier of at least 1.";
    return;
  }
  const pay = rate * hours * multiplier;
  result.innerHTML = `<strong>${pay.toFixed(2)} ${escapeHtml(currency)}</strong>${hours.toFixed(2)} overtime hours × ${rate.toFixed(2)} × ${multiplier.toFixed(2)}`;
});

function escapeHtml(value) {
  return value.replace(/[&<>"']/g, (char) => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[char]));
}

const days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
const timesheetRows = $("timesheet-rows");
days.forEach((day) => {
  const row = document.createElement("label");
  row.className = "timesheet-row";
  row.innerHTML = `<span>${day}</span><input type="number" min="0" max="24" step="0.25" value="0" aria-label="${day} hours">`;
  row.querySelector("input").addEventListener("input", updateWeeklyTotal);
  timesheetRows.appendChild(row);
});

function getTimesheetData() {
  return [...timesheetRows.querySelectorAll(".timesheet-row")].map((row) => ({
    Day: row.querySelector("span").textContent,
    "Hours Worked": Number(row.querySelector("input").value) || 0
  }));
}

function updateWeeklyTotal() {
  const total = getTimesheetData().reduce((sum, item) => sum + item["Hours Worked"], 0);
  $("weekly-total").textContent = `${total.toFixed(2)} hrs`;
}

$("export-timesheet").addEventListener("click", () => {
  const note = $("export-note");
  const data = getTimesheetData();
  const total = data.reduce((sum, item) => sum + item["Hours Worked"], 0);
  if (!window.XLSX) {
    note.textContent = "Excel export library could not load. Check your internet connection and try again.";
    return;
  }
  const worksheet = XLSX.utils.json_to_sheet([...data, {Day: "Weekly total", "Hours Worked": total}]);
  worksheet["!cols"] = [{wch: 20}, {wch: 18}];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Weekly Timesheet");
  XLSX.writeFile(workbook, "workhourskit-weekly-timesheet.xlsx");
  note.textContent = "Your Excel timesheet has been downloaded.";
});

$("year").textContent = new Date().getFullYear();
updateWeeklyTotal();

(() => {
 const $ = id => document.getElementById(id), body = $("attendance-body");
 if (!body) return;
 const month = $("attendance-month"), now = new Date();
 month.value = `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}`;
 let rows = [];
 const mins = v => {
   if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(v||"")) return null;
   const a=v.split(":").map(Number); return a[0]*60+a[1];
 };
 const calc = r => {
   if(r.status!=="Present") return {worked:0,ot:0,error:""};
   const a=mins(r.in), b0=mins(r.out), br=Number(r.br);
   if(a===null||b0===null) return {worked:0,ot:0,error:"Enter valid clock-in and clock-out times."};
   if(!Number.isFinite(br)||br<0) return {worked:0,ot:0,error:"Break must be zero or greater."};
   const b=b0<=a?b0+1440:b0, duration=b-a;
   if(br>duration) return {worked:0,ot:0,error:"Break cannot exceed shift duration."};
   const standard=Number($("attendance-standard").value);
   if(!Number.isFinite(standard)||standard<0||standard>24) return {worked:0,ot:0,error:"Standard hours must be between 0 and 24."};
   const worked=(duration-br)/60; return {worked,ot:Math.max(0,worked-standard),error:""};
 };
 function render(){
   body.innerHTML=""; let present=0,total=0,ot=0,errors=0;
   rows.forEach((r,i)=>{
     const c=calc(r); if(r.status==="Present")present++; total+=c.worked;ot+=c.ot;if(c.error)errors++;
     const tr=document.createElement("tr");
     tr.innerHTML=`<td>${r.date}</td><td>${r.day}</td>
       <td><select data-i="${i}" data-k="status">${["Present","Absent","Leave","Weekend"].map(x=>`<option ${r.status===x?"selected":""}>${x}</option>`).join("")}</select></td>
       <td><input type="time" data-i="${i}" data-k="in" value="${r.in}"></td>
       <td><input type="time" data-i="${i}" data-k="out" value="${r.out}"></td>
       <td><input type="number" min="0" step="1" data-i="${i}" data-k="br" value="${r.br}"></td>
       <td>${c.error?"—":c.worked.toFixed(2)}</td><td>${c.error?"—":c.ot.toFixed(2)}</td>`;
     body.appendChild(tr);
     if(c.error){const er=document.createElement("tr"),td=document.createElement("td");er.className="attendance-error-row";td.colSpan=8;td.textContent=r.date+": "+c.error;er.appendChild(td);body.appendChild(er);}
   });
   $("attendance-days").textContent=present;
   $("attendance-total").textContent=total.toFixed(2);
   $("attendance-overtime").textContent=ot.toFixed(2);
   $("attendance-message").textContent=errors?`Please correct ${errors} row(s) before exporting.`:`${rows.length} day(s) ready.`;
 }
 function generate(){
   if(!/^\d{4}-\d{2}$/.test(month.value)){ $("attendance-message").textContent="Select a valid month.";return;}
   const [y,m]=month.value.split("-").map(Number), count=new Date(y,m,0).getDate();
   rows=Array.from({length:count},(_,i)=>{
     const d=new Date(y,m-1,i+1), weekend=d.getDay()===0||d.getDay()===6;
     return {date:`${y}-${String(m).padStart(2,"0")}-${String(i+1).padStart(2,"0")}`,
       day:d.toLocaleDateString("en-US",{weekday:"long"}),status:weekend?"Weekend":"Present",
       in:weekend?"":"09:00",out:weekend?"":"17:00",br:weekend?0:60};
   }); render();
 }
 body.addEventListener("change",e=>{
   const i=Number(e.target.dataset.i),k=e.target.dataset.k;
   if(Number.isInteger(i)&&rows[i]&&k){rows[i][k]=e.target.value;render();}
 });
 $("attendance-generate").addEventListener("click",generate);
 $("attendance-standard").addEventListener("change",render);
 $("attendance-export").addEventListener("click",()=>{
   if(!rows.length)generate();
   const data=rows.map(r=>({...r,...calc(r)}));
   if(data.some(r=>r.error)){ $("attendance-message").textContent="Fix invalid rows before exporting.";return;}
   if(typeof XLSX==="undefined"){ $("attendance-message").textContent="Excel export library is unavailable.";return;}
   const detail=data.map(r=>({Date:r.date,Day:r.day,Status:r.status,"Clock In":r.in,"Clock Out":r.out,
     "Break (minutes)":Number(r.br),"Worked Hours":+r.worked.toFixed(2),"Overtime Hours":+r.ot.toFixed(2)}));
   const summary=[{Employee:$("attendance-employee").value.trim(),Month:month.value,
     "Days Present":data.filter(r=>r.status==="Present").length,
     "Total Worked Hours":+data.reduce((s,r)=>s+r.worked,0).toFixed(2),
     "Total Overtime Hours":+data.reduce((s,r)=>s+r.ot,0).toFixed(2),
     "Standard Hours Per Day":Number($("attendance-standard").value)}];
   const wb=XLSX.utils.book_new();
   XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(detail),"Attendance");
   XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(summary),"Summary");
   const employee=($("attendance-employee").value.trim()||"employee").replace(/[^a-z0-9_-]+/gi,"-");
   XLSX.writeFile(wb,`workhourskit-attendance-${employee}-${month.value}.xlsx`);
 });
 generate();
})();
