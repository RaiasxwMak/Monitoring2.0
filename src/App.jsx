import { useState, useEffect } from 'react'
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { parseWorkbook } from './parse.js'

const DYN = ['Положительная', 'Без изменений', 'Требует внимания']
const pct = s => (s.held > 0 ? Math.round((s.att / s.held) * 100) : 0)
const dynOf = s => s.dyn || (!s.l1 || !s.l2 ? '' : s.l2 > s.l1 ? DYN[0] : s.l2 < s.l1 ? DYN[2] : DYN[1])
const load = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d } catch { return d } }
const save = (blob, name) => { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; a.click() }
const safe = n => n.replace(/[\\/:*?"<>|]/g, '_').trim()
const mLabel = m => (m ? m.slice(5, 7) + '.' + m.slice(0, 4) : '')

async function groupBook(g, month) {
  const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Мониторинг')
  const border = { top: { style: 'thin', color: { argb: 'FFB8C4CE' } }, left: { style: 'thin', color: { argb: 'FFB8C4CE' } }, bottom: { style: 'thin', color: { argb: 'FFB8C4CE' } }, right: { style: 'thin', color: { argb: 'FFB8C4CE' } } }
  ws.addRow(['Ежемесячный мониторинг обучения']).getCell(1).font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF0F766E' } }
  ;[['Группа / курс', g.name], ['Педагог', g.teacher || ''], ['Отчётный месяц', mLabel(month)]].forEach(r => { const row = ws.addRow(r); row.getCell(1).font = { name: 'Arial', bold: true }; row.getCell(2).font = { name: 'Arial', bold: true, color: { argb: 'FF0000FF' } } })
  ws.addRow([])
  const hr = ws.addRow(['ФИО ученика', 'Проведено занятий', 'Посещено занятий', '% посещаемости', 'Уровень знаний в начале месяца (1–5)', 'Уровень знаний в конце месяца (1–5)', 'Изменение за месяц', 'Динамика', 'Успехи', 'Трудности', 'Рекомендации'])
  hr.height = 48
  hr.eachCell(c => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } }; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; c.border = border })
  g.students.forEach((s, i) => {
    const r = 7 + i
    const row = ws.addRow([s.name, s.held, s.att,
      { formula: `IF(B${r}>0,C${r}/B${r},"")`, result: s.held > 0 ? s.att / s.held : '' }, s.l1 || null, s.l2 || null,
      { formula: `IF(AND(ISNUMBER(E${r}),ISNUMBER(F${r})),F${r}-E${r},"")`, result: s.l1 && s.l2 ? s.l2 - s.l1 : '' }, dynOf(s), s.ach, s.dif, s.rec])
    row.eachCell({ includeEmpty: true }, (c, n) => { c.font = { name: 'Arial', size: 10 }; c.border = border; c.alignment = { vertical: 'top', wrapText: true, horizontal: n === 1 || n >= 9 ? 'left' : 'center' } })
    row.getCell(4).numFmt = '0%'; row.getCell(7).numFmt = '+0;-0;0'
    row.getCell(8).dataValidation = { type: 'list', allowBlank: true, formulae: ['"Положительная,Без изменений,Требует внимания"'] }
    ;[5, 6].forEach(n => { row.getCell(n).dataValidation = { type: 'whole', operator: 'between', formulae: [1, 5], allowBlank: true, showErrorMessage: true, error: 'Оценка от 1 до 5' } })
  })
  ;[30, 11, 11, 13, 14, 14, 11, 18, 44, 44, 44].forEach((w, i) => (ws.getColumn(i + 1).width = w))
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 6 }]
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
  return wb.xlsx.writeBuffer()
}

export default function App() {
  const [groups, setGroups] = useState(load('groups', []))
  const [month, setMonth] = useState(load('month', ''))
  const [cur, setCur] = useState(0)
  const [busy, setBusy] = useState(false)
  useEffect(() => { localStorage.setItem('groups', JSON.stringify(groups)); localStorage.setItem('month', JSON.stringify(month)) }, [groups, month])

  const onFile = async e => {
    const f = e.target.files[0]; if (!f) return
    try {
      const gs = parseWorkbook(XLSX.read(await f.arrayBuffer(), { cellDates: true }))
      if (!gs.length) return alert('Не нашла листов с колонкой «ФИО»')
      if (groups.length && !confirm('Заменить текущие группы новыми из файла? Введённые оценки и тексты будут потеряны (сначала можно сохранить проект).')) return
      setGroups(gs); setCur(0); setMonth(gs[0].dates[0]?.slice(0, 7) || '')
    } catch (err) { alert('Не удалось прочитать файл: ' + err.message) }
    e.target.value = ''
  }
  const g = groups[cur]
  const setG = patch => setGroups(a => a.map((x, i) => (i === cur ? { ...x, ...patch } : x)))
  const setS = (id, patch) => setG({ students: g.students.map(s => (s.id === id ? { ...s, ...patch } : s)) })
  const one = async x => save(new Blob([await groupBook(x, month)]), `${safe(x.name)}_${month}.xlsx`)
  const all = async () => {
    setBusy(true); const z = new JSZip()
    for (const x of groups) z.file(`${safe(x.name)}_${month}.xlsx`, await groupBook(x, month))
    save(await z.generateAsync({ type: 'blob' }), `мониторинг_${month}.zip`); setBusy(false)
  }
  const saveProj = () => save(new Blob([JSON.stringify({ groups, month })], { type: 'application/json' }), `проект_${month || 'мониторинг'}.json`)
  const loadProj = async e => { const f = e.target.files[0]; if (!f) return; try { const d = JSON.parse(await f.text()); setGroups(d.groups); setMonth(d.month); setCur(0) } catch { alert('Это не файл проекта') } e.target.value = '' }
  const avg = x => (x.students.length ? Math.round(x.students.reduce((a, s) => a + pct(s), 0) / x.students.length) : 0)

  return (<div className="app"><style>{CSS}</style>
    <header><h1>Мониторинг обучения</h1>
      <div className="bar">
        <label className="btn">Загрузить Excel с посещаемостью<input hidden type="file" accept=".xlsx,.xls" onChange={onFile} /></label>
        <label>Месяц <input type="month" value={month} onChange={e => setMonth(e.target.value)} /></label>
        {groups.length > 0 && <><button onClick={all} disabled={busy}>{busy ? 'Готовлю…' : 'Скачать все группы (zip)'}</button>
          <button onClick={saveProj}>Сохранить проект</button></>}
        <label className="btn2">Открыть проект<input hidden type="file" accept=".json" onChange={loadProj} /></label>
      </div></header>

    {!g && <p className="empty">Загрузите Excel: каждая вкладка станет группой, посещаемость посчитается автоматически.</p>}
    {g && <>
      <nav className="tabs">{groups.map((x, i) => <button key={i} className={i === cur ? 'on' : ''} onClick={() => setCur(i)}>{x.name}<small> {x.students.length} уч. · {avg(x)}%</small></button>)}</nav>
      <div className="meta">
        <label>Группа / курс <input value={g.name} onChange={e => setG({ name: e.target.value })} /></label>
        <label>Педагог <input value={g.teacher} onChange={e => setG({ teacher: e.target.value })} placeholder="И.И. Иванова" /></label>
        <button onClick={() => one(g)}>Скачать Excel этой группы</button>
      </div>
      <p className="hint">Занятий в группе по таблице: {g.dates.length}. Посещаемость считается автоматически (1 = был, «нет/болеет» = не был). Значок ⚠ — в таблице были пустые клетки или пометки, проверьте и при необходимости поправьте числа вручную.</p>
      <div className="wrap"><table>
        <thead><tr><th className="nm">ФИО ученика</th><th>Проведено</th><th>Посещено</th><th>%</th><th>Уровень в начале</th><th>Уровень в конце</th><th>Изм.</th><th>Динамика</th><th>Успехи</th><th>Трудности</th><th>Рекомендации</th></tr></thead>
        <tbody>{g.students.map(s => { const d = dynOf(s); const warn = [s.blank && `пустых клеток: ${s.blank}`, s.na && `особых пометок (не учтены): ${s.na}`].filter(Boolean).join('; '); return (
          <tr key={s.id}>
            <td className="nm">{s.name}{warn && <span className="warn" title={warn}> ⚠</span>}</td>
            <td><input className="n" type="number" min="0" value={s.held} onChange={e => setS(s.id, { held: +e.target.value })} /></td>
            <td><input className="n" type="number" min="0" value={s.att} onChange={e => setS(s.id, { att: +e.target.value })} /></td>
            <td><b>{pct(s)}%</b></td>
            {['l1', 'l2'].map(k => <td key={k}><select value={s[k] || ''} onChange={e => setS(s.id, { [k]: +e.target.value })}><option value="">—</option>{[1, 2, 3, 4, 5].map(n => <option key={n}>{n}</option>)}</select></td>)}
            <td>{s.l1 && s.l2 ? (s.l2 - s.l1 > 0 ? '+' : '') + (s.l2 - s.l1) : ''}</td>
            <td><select className={'dy d' + DYN.indexOf(d)} value={d} onChange={e => setS(s.id, { dyn: e.target.value })}><option value="">—</option>{DYN.map(x => <option key={x}>{x}</option>)}</select></td>
            {['ach', 'dif', 'rec'].map(k => <td key={k}><textarea rows="2" value={s[k]} onChange={e => setS(s.id, { [k]: e.target.value })} /></td>)}
          </tr>) })}</tbody></table></div></>}
  </div>)
}

const CSS = `
:root{--ink:#16324a;--line:#d5dde5;--acc:#0f766e}*{box-sizing:border-box}
body{margin:0;background:#f6f8fa;color:var(--ink);font:14px/1.4 system-ui,-apple-system,"Segoe UI",sans-serif}
.app{padding:14px}h1{margin:0 0 10px;font-size:24px}.bar,.meta{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin-bottom:10px}
button,.btn,.btn2{cursor:pointer;border:1px solid var(--line);background:#fff;color:var(--ink);border-radius:6px;padding:8px 12px;font:inherit}
.btn{background:var(--acc);color:#fff;border-color:var(--acc);font-weight:600}button:hover{border-color:var(--acc)}
label{font-weight:600;font-size:13px}label input{display:block;margin-top:3px;padding:7px;border:1px solid var(--line);border-radius:6px;font:inherit}
.tabs{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0}.tabs button small{color:#5b7186}.tabs .on{background:var(--acc);color:#fff;border-color:var(--acc)}.tabs .on small{color:#d9f0ed}
.hint{color:#5b7186;font-size:13px;margin:6px 0}.empty{text-align:center;color:#5b7186;padding:40px 0}
.wrap{overflow:auto;border:1px solid var(--line);border-radius:8px;background:#fff;max-height:75vh}
table{border-collapse:collapse;min-width:1300px;width:100%}th{position:sticky;top:0;background:var(--acc);color:#fff;padding:8px;font-size:12px;z-index:2}
td{border:1px solid var(--line);padding:4px;vertical-align:top;text-align:center}td.nm,th.nm{text-align:left;position:sticky;left:0;background:#fff;min-width:190px;z-index:1;font-weight:600}th.nm{background:var(--acc);z-index:3}
.n{width:60px}input.n,select,textarea{padding:5px;border:1px solid var(--line);border-radius:5px;font:inherit}textarea{width:230px;resize:vertical}
.dy{width:150px}.d0{background:#d9f0ed;color:var(--acc);font-weight:600}.d2{background:#fdecd2;color:#b45309;font-weight:600}.warn{color:#b45309;cursor:help}
`
