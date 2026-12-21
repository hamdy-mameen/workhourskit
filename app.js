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
