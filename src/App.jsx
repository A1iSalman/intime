import { useState, useEffect } from 'react'
import './App.css'
import ExcelJS from 'exceljs'
import calendarImg from './assets/calendar.png'
import AttendanceCalendar from './AttendanceCalendar'
import { getDayOff, getDaysInMonth, getMarkedType, loadHolidays } from './attendance'

// Excel letter of a column number, e.g. 3 -> C, 33 -> AG
const columnLetter = (col) => (col > 26 ? 'A' : '') + String.fromCharCode(65 + (col - 1) % 26)

// Row totals (column AH) and daily totals (rows 19 and 24).
// The results are saved inside the file, so they show even where Excel doesn't
// recalculate: Protected View, email previews and phones.
function fillTotals(sheet) {
  const firstCol = 3   // C
  const lastCol = 33   // AG
  const totalCol = 34  // AH
  const serviceRows = [13, 14, 15, 16, 17, 18]
  const nonServiceRows = [21, 22, 23]

  // iPads report themselves as Macs, but Macs have no touch screen
  const isMobile = /iPhone|iPad|iPod|Android/i.test(navigator.userAgent)
    || (/Macintosh/i.test(navigator.userAgent) && navigator.maxTouchPoints > 1)

  const setTotal = (row, formula, result) => {
    sheet.getCell(row, totalCol).value = isMobile ? result : { formula, result }
  }

  const sumRow = (row) => {
    let sum = 0
    for (let col = firstCol; col <= lastCol; col++) sum += Number(sheet.getCell(row, col).value) || 0
    setTotal(row, `SUM(C${row}:AG${row})`, sum)
    return sum
  }
  const totalService = serviceRows.reduce((sum, row) => sum + sumRow(row), 0)
  const totalNonService = nonServiceRows.reduce((sum, row) => sum + sumRow(row), 0)
  setTotal(19, 'SUM(AH13:AH18)', totalService)
  setTotal(24, 'SUM(AH21:AH23)', totalNonService)
  setTotal(25, 'AH19+AH24', totalService + totalNonService)

  for (let col = firstCol; col <= lastCol; col++) {
    const letter = columnLetter(col)
    const sumCol = (rows) => rows.reduce((sum, row) => sum + (Number(sheet.getCell(row, col).value) || 0), 0)
    sheet.getCell(19, col).value = { formula: `SUM(${letter}13:${letter}18)`, result: sumCol(serviceRows) }
    sheet.getCell(24, col).value = { formula: `SUM(${letter}21:${letter}23)`, result: sumCol(nonServiceRows) }
  }
}

function App() {
  // Date variables
  const now = new Date()
  const month = now.getMonth() + 1
  const monthName = now.toLocaleString('en-GB', { month: 'long' })
  const year = now.getFullYear()
  const prevMonthName = new Date(year, month - 2).toLocaleString('en-GB', { month: 'long' })
  const prevMonth = month === 1 ? 12 : month - 1
  const prevYear = month === 1 ? year - 1 : year

  // User state variables
  const [userName, setName] = useState("")
  const [userPosition, setPosition] = useState("")
  const [userIGG, setIGG] = useState("")
  const [userSGCnu, setSGCnu] = useState("")
  const [forCurrentMonth, setForCurrentMonth] = useState(true)

  const targetMonth = forCurrentMonth ? month : prevMonth
  const targetYear = forCurrentMonth ? year : prevYear
  const targetMonthName = forCurrentMonth ? monthName : prevMonthName

  // Attendance state
  const [marks, setMarks] = useState({})
  const [holidays, setHolidays] = useState([])

  // Feedback under the form: { type: 'error' | 'success', text }
  const [message, setMessage] = useState(null)
  const [isGenerating, setIsGenerating] = useState(false)

  // Load saved user info
  useEffect(() => {
    const saved = JSON.parse(localStorage.getItem('userData') || '{}')
    // eslint-disable-next-line react-hooks/set-state-in-effect
    if (saved.name) setName(saved.name)
    if (saved.position) setPosition(saved.position)
    if (saved.igg) setIGG(saved.igg)
    if (saved.sgc) setSGCnu(saved.sgc)
  }, [])

  // Show the holidays on the calendar. If this fails, Generate tries again.
  useEffect(() => {
    loadHolidays().then(setHolidays).catch(err => console.warn(err))
  }, [])

  async function handleGenerate() {
    if (!userName.trim()) {
      setMessage({ type: 'error', text: 'Please enter your full name.' })
      return
    }
    if (!/^[0-9]+$/.test(userSGCnu.trim())) {
      setMessage({ type: 'error', text: 'Please enter your SGC number, using digits 0-9 only.' })
      return
    }

    setMessage(null)
    setIsGenerating(true)
    try {
      await generateTimesheet()
    } catch (err) {
      console.error(err)
      setMessage({ type: 'error', text: "The timesheet couldn't be created. Please check your connection and try again." })
    } finally {
      setIsGenerating(false)
    }
  }

  async function generateTimesheet() {
    // Holidays
    let latestHolidays
    try {
      latestHolidays = await loadHolidays()
      setHolidays(latestHolidays)
    } catch (err) {
      console.error(err)
      setMessage({ type: 'error', text: "The public holidays couldn't be loaded, so no timesheet was created. Please try again." })
      return
    }

    const response = await fetch(`${import.meta.env.BASE_URL}Timesheet.xlsx`)
    if (!response.ok) throw new Error(`Timesheet.xlsx returned ${response.status}`)
    const buffer = await response.arrayBuffer()
    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.load(buffer)
    workbook.calcProperties.fullCalcOnLoad = true
    const sheet = workbook.worksheets[0]

    // User Information
    const name = userName.trim()
    const sgc = userSGCnu.trim()
    sheet.getCell('C9').value = name
    sheet.getCell('G9').value = userPosition
    sheet.getCell('L9').value = userIGG
    sheet.getCell('S9').value = Number(sgc)
    sheet.getCell('AB5').value = targetMonthName
    sheet.getCell('AB7').value = targetYear

    // Fill Timesheet Data
    const setDay = (day, row, code) => {
      const col = day + 2 // day 1 is column C
      sheet.getCell(row, col).value = 1
      sheet.getCell(26, col).value = code
    }

    for (let day = 1; day <= getDaysInMonth(targetYear, targetMonth); day++) {
      const dayOff = getDayOff(targetYear, targetMonth, day, latestHolidays)
      const type = getMarkedType(targetYear, targetMonth, day, latestHolidays, marks)

      // Marked days come first, because a mission also covers its weekends
      if (type) setDay(day, type.row, type.code)
      else if (dayOff === 'friday') setDay(day, 21, 'F')
      else if (dayOff === 'saturday') setDay(day, 21, 'Y')
      else if (dayOff === 'holiday') setDay(day, 21, 'H')
      else setDay(day, 14, 'T5')
    }

    fillTotals(sheet)

    localStorage.setItem('userData', JSON.stringify({
      name,
      position: userPosition,
      igg: userIGG,
      sgc
    }))

    // Download
    const out = await workbook.xlsx.writeBuffer()
    const blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `${name} Timesheet ${targetMonthName} ${targetYear}.xlsx`
    a.click()
    setTimeout(() => URL.revokeObjectURL(url), 60000)

    setMessage({ type: 'success', text: 'Timesheet downloaded.' })
  }

  return (
    <>
      <div className="mainWrapper">
        <div className="rightsCard">
          <div className="titleWrapper">
            <img src={calendarImg} alt="" />
            <h1>InTime</h1>
          </div>
          <p className='appInfo'>A light weight web application used to generate monthly timesheets for SGC secondees in Basra.</p>
          <p className='devInfo'>Developed by <span>Ali ALQATRANI</span></p>
        </div>
        <div className='card'>
          <div className="subWrapper">
            <p className="infoHeader">Employee Info</p>
            <div className="infoWrapper">
              <div>
                <p>Full Name</p>
                <input type="text" value={userName} spellCheck="false" onChange={(e) => {setName(e.target.value)}}/>
              </div>
              <div>
                <p>Position</p>
                <input type="text" value={userPosition} spellCheck="false" onChange={(e) => {setPosition(e.target.value)}}/>
              </div>
              <div>
                <p>IGG</p>
                <input type="text" value={userIGG} spellCheck="false" onChange={(e) => {setIGG(e.target.value)}}/>
              </div>
              <div>
                <p>SGC Number</p>
                <input type="text" value={userSGCnu} spellCheck="false" onChange={(e) => {setSGCnu(e.target.value)}}/>
              </div>
            </div>
          </div>
          <div className="subWrapper">
            <p className="infoHeader">period</p>
            <div className="monthSwitcher">
              <div 
                className={forCurrentMonth ? 'current activeMonth' : 'current'}
                onClick={() => setForCurrentMonth(true)}
              >{monthName + ", " + year}</div>
              <div 
                className={!forCurrentMonth ? 'previous activeMonth' : 'previous'}
                onClick={() => setForCurrentMonth(false)}
              >{prevMonthName + ", " + prevYear}</div>
            </div>
          </div> 
          <div className="subWrapper attendance">
            <p className="infoHeader">attendance</p>
            <AttendanceCalendar
              key={`${targetYear}-${targetMonth}`}
              year={targetYear}
              month={targetMonth}
              monthName={targetMonthName}
              holidays={holidays}
              marks={marks}
              setMarks={setMarks}
            />
          </div>
          <div className="generateWrapper">
            <button className='generateButton' onClick={handleGenerate} disabled={isGenerating}>
              {isGenerating ? 'Generating...' : 'Generate'}
            </button>
            <p className={`formMessage ${message?.type ?? ''}`} role="status">{message?.text}</p>
          </div>
        </div>
      </div>
    </>
  )
}

export default App
