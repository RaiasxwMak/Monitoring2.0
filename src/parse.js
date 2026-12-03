import * as XLSX from 'xlsx'
const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim().toLowerCase()
// P = был, A = не был, B = пусто (тоже пропуск), N = особая пометка вроде «2 смена» (в расчёт не берётся)
export function classify(v) {
  if (v instanceof Date) return 'N'
  const s = norm(v)
  if (!s) return 'B'
  if (/^(1|\+|✓)$/.test(s)) return 'P'
  if (/^(нет|н$|б$|болеет|болел|отсутств)/.test(s)) return 'A'
  return 'N'
}
export function parseWorkbook(wb) {
  const groups = []
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name]
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true })
    for (const m of ws['!merges'] || []) { // размножаем значение объединённых ячеек
      const v = rows[m.s.r]?.[m.s.c]
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) { rows[r] = rows[r] || []; rows[r][c] = v }
    }
    const h = rows.findIndex((r, i) => i < 10 && r?.some(c => norm(c) === 'фио'))
    if (h < 0) continue
    const head = rows[h], iName = head.findIndex(c => norm(c) === 'фио'), iCourse = head.findIndex(c => norm(c) === 'курс')
    const body = rows.slice(h + 1).filter(r => r && String(r[iName] ?? '').trim() && !/^\d+$/.test(String(r[iName]).trim()))
    // столбцы-даты; столбец, где написано «каникулы», считается днём без занятий
    const dates = head.map((c, i) => ({ c, i })).filter(x => x.c instanceof Date || (typeof x.c === 'number' && x.c > 40000 && x.c < 60000))
      .filter(x => !body.some(r => /каникул/.test(norm(r[x.i]))))
      .filter(x => body.some(r => classify(r[x.i]) !== 'B')) // дата без единой отметки — занятие не проводилось / не заполнено
    const toISO = c => (c instanceof Date ? c : new Date(Math.round((c - 25569) * 864e5))).toISOString().slice(0, 10)
    const students = body.map(r => {
      let held = 0, att = 0, blank = 0, na = 0
      for (const d of dates) { const k = classify(r[d.i]); if (k === 'P') { held++; att++ } else if (k === 'A' || k === 'B') { held++; if (k === 'B') blank++ } else na++ }
      return { id: name + '|' + String(r[iName]).trim(), name: String(r[iName]).trim().replace(/\s+/g, ' '), course: iCourse >= 0 ? String(r[iCourse] ?? '').trim() : '', held, att, blank, na, l1: 0, l2: 0, ach: '', dif: '', rec: '' }
    })
    groups.push({ name, teacher: '', dates: dates.map(d => toISO(d.c)), students })
  }
  return groups
}