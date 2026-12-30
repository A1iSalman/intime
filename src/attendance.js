// The types of day a person can mark on the calendar.
// code = SGC payroll code (row 26), row = the timesheet row that gets the "1"
export const DAY_TYPES = [
  { id: 'leave', label: 'Leave', code: 'N', row: 22 },
  { id: 'sick', label: 'Sick Leave', code: 'S', row: 22 },
  { id: 'mission', label: 'Mission', code: 'P', row: 17 },
  { id: 'training', label: 'Training', code: 'L', row: 14 },
]

export function toDateStr(year, month, day) {
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
}

export function getDaysInMonth(year, month) {
  return new Date(year, month, 0).getDate()
}

// Returns 'friday', 'saturday', 'holiday' or null for a normal working day.
// Uses day numbers, not day names, so it works in any browser language.
export function getDayOff(year, month, day, holidays) {
  const weekday = new Date(year, month - 1, day).getDay()
  if (weekday === 5) return 'friday'
  if (weekday === 6) return 'saturday'
  if (holidays.includes(toDateStr(year, month, day))) return 'holiday'
  return null
}

// Weekends inside a mission count as mission days. Every other type is for
// working days only, and public holidays always stay holidays.
export function canMark(typeId, dayOff) {
  if (!dayOff) return true
  return typeId === 'mission' && dayOff !== 'holiday'
}

// The type that applies to a day, or undefined for a normal day, weekend or holiday
export function getMarkedType(year, month, day, holidays, marks) {
  const type = DAY_TYPES.find(t => t.id === marks[toDateStr(year, month, day)])
  return type && canMark(type.id, getDayOff(year, month, day, holidays)) ? type : undefined
}

// Throws if the list can't be loaded, so holidays are never silently
// written as working days.
export async function loadHolidays() {
  const res = await fetch(`${import.meta.env.BASE_URL}holidays.txt?t=${Date.now()}`)
  if (!res.ok) throw new Error(`holidays.txt returned ${res.status}`)
  const text = await res.text()
  const dates = text.split('\n')
    .map(line => line.split('#')[0].trim())
    .filter(line => /^\d{4}-\d{2}-\d{2}$/.test(line))
  if (dates.length === 0) throw new Error('holidays.txt has no dates')
  return dates
}
