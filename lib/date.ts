export function toLocalISO(d: Date): string {
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

export function startOfWeek(d: Date): Date {
  const date = new Date(d);
  const day = date.getDay();
  const diff = date.getDate() - day + (day === 0 ? -6 : 1);
  date.setDate(diff);
  date.setHours(0, 0, 0, 0);
  return date;
}

export function addDays(d: Date, days: number): Date {
  const next = new Date(d);
  next.setDate(next.getDate() + days);
  return next;
}

export function formatWeekLabel(weekStart: Date): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const dd = String(weekStart.getDate()).padStart(2, '0');
  const mon = months[weekStart.getMonth()];
  const yyyy = weekStart.getFullYear();
  return `Week of ${dd} ${mon} ${yyyy}`;
}

export function formatMonthWeekHeader(weekStart: Date): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const friday = addDays(weekStart, 4);
  const weekOfMonth = Math.ceil(friday.getDate() / 7);
  const monStart = months[weekStart.getMonth()];
  const monFri = months[friday.getMonth()];
  const dStart = String(weekStart.getDate()).padStart(2, '0');
  const dFri = String(friday.getDate()).padStart(2, '0');
  return `${monFri} Week ${weekOfMonth} (${dStart} ${monStart} – ${dFri} ${monFri} ${friday.getFullYear()})`;
}

export function getDefaultReportingDate(now = new Date()): string {
  // When updating on Monday, default to previous week's Friday; otherwise use today.
  if (now.getDay() === 1) {
    return toLocalISO(addDays(now, -3));
  }
  return toLocalISO(now);
}
