import { useEffect, useRef, useState } from 'react'
import { DAY_TYPES, canMark, getDayOff, getDaysInMonth, getMarkedType, toDateStr } from './attendance'

const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']

// marks: { '2026-12-06': 'leave', ... }
function AttendanceCalendar({ year, month, monthName, holidays, marks, setMarks }) {
  const [activeType, setActiveType] = useState('leave')
  const wasDragged = useRef(false)
  const stopDrag = useRef(null)

  const days = Array.from({ length: getDaysInMonth(year, month) }, (_, i) => i + 1)
  const emptyCells = new Date(year, month - 1, 1).getDay()
  const markOf = (day) => marks[toDateStr(year, month, day)]
  const hasMarks = days.some(markOf)

  // Stop listening if the calendar goes away in the middle of a drag
  useEffect(() => () => stopDrag.current?.(), [])

  // Marks every day the selected type can be used on, from one day to another,
  // or clears them if the first day already had that type
  function applyRange(from, to) {
    const clearing = markOf(from) === activeType
    const next = { ...marks }
    for (let day = Math.min(from, to); day <= Math.max(from, to); day++) {
      const key = toDateStr(year, month, day)
      // Deleting also turns a mission weekend back into a normal weekend
      // when the mission is replaced by leave, for example
      if (clearing || !canMark(activeType, getDayOff(year, month, day, holidays))) delete next[key]
      else next[key] = activeType
    }
    setMarks(next)
  }

  function startDrag(e, firstDay) {
    if (e.button !== 0) return
    stopDrag.current?.()
    wasDragged.current = false
    const pointerId = e.pointerId

    function onMove(ev) {
      if (ev.pointerId !== pointerId) return
      // On a phone, an up/down swipe is the person scrolling the page
      if (ev.pointerType === 'touch' && !wasDragged.current) {
        const movedX = Math.abs(ev.clientX - e.clientX)
        const movedY = Math.abs(ev.clientY - e.clientY)
        if (movedY > 8 && movedY > movedX) {
          wasDragged.current = true
          stop()
          return
        }
      }
      const cell = document.elementFromPoint(ev.clientX, ev.clientY)?.closest('[data-day]')
      if (!cell) return
      const day = Number(cell.dataset.day)
      if (day === firstDay && !wasDragged.current) return
      wasDragged.current = true
      applyRange(firstDay, day)
    }
    function stop() {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', stop)
      window.removeEventListener('pointercancel', stop)
      stopDrag.current = null
    }
    stopDrag.current = stop
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', stop)
    window.addEventListener('pointercancel', stop)
  }

  function handleClick(e, day) {
    // detail is 0 when the click comes from the keyboard
    if (wasDragged.current && e.detail !== 0) return
    applyRange(day, day)
  }

  function clearMonth() {
    const next = { ...marks }
    days.forEach(day => delete next[toDateStr(year, month, day)])
    setMarks(next)
  }

  return (
    <div>
      <div className="typePicker" role="group" aria-label="Type of day">
        {DAY_TYPES.map(type => {
          const count = days.filter(day =>
            getMarkedType(year, month, day, holidays, marks) === type
          ).length
          return (
            <button
              key={type.id}
              type="button"
              className={`typeButton ${type.id} ${activeType === type.id ? 'activeType' : ''}`}
              aria-pressed={activeType === type.id}
              onClick={() => setActiveType(type.id)}
            >
              <span>{type.label}</span>
              {count > 0 && <span className="typeCount">{count}</span>}
            </button>
          )
        })}
      </div>

      <div className="calendar" role="group" aria-label={`${monthName} ${year}`}>
        {WEEKDAYS.map(name => <span key={name} className="weekday">{name}</span>)}
        {days.map(day => {
          const dayOff = getDayOff(year, month, day, holidays)
          const type = getMarkedType(year, month, day, holidays, marks)
          const locked = !type && !canMark(activeType, dayOff)
          const status = type ? type.label : dayOff === 'holiday' ? 'Public holiday' : dayOff ? 'Weekend' : undefined
          return (
            <button
              key={day}
              type="button"
              data-day={day}
              className={`day ${dayOff && !type ? 'dayOff' : ''} ${locked ? 'locked' : ''} ${type ? type.id : ''}`}
              style={day === 1 ? { gridColumnStart: emptyCells + 1 } : undefined}
              aria-disabled={locked ? true : undefined}
              aria-pressed={locked ? undefined : Boolean(type)}
              aria-label={`${day} ${monthName}${status ? `, ${status}` : ''}`}
              title={status}
              onPointerDown={(e) => startDrag(e, day)}
              onClick={(e) => handleClick(e, day)}
            >
              {day}
              {dayOff === 'holiday' && <small>H</small>}
              {type && <small>{type.code}</small>}
            </button>
          )
        })}
      </div>

      <div className="calendarFooter">
        <span>
          {activeType === 'mission'
            ? 'Click a day or drag across the whole mission. Weekends inside it count too.'
            : 'Pick a type, then click a day or drag across several.'}
        </span>
        {hasMarks && <button type="button" onClick={clearMonth}>Clear</button>}
      </div>
    </div>
  )
}

export default AttendanceCalendar
