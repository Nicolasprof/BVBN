import React, { useMemo, useState } from 'react'

function stripDiacritics(s) {
  return (s ?? '').toString().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
}
function normalizeText(s, enabled = true) {
  let out = (s ?? '').toString().replace(/\s+/g, ' ').trim()
  if (enabled) out = stripDiacritics(out).toUpperCase()
  return out
}
function onlyDigits(s) {
  return (s ?? '').toString().replace(/\D+/g, '')
}
function colToIndex(col) {
  const s = (col ?? '').toString().trim().toUpperCase()
  if (!s) return null
  let n = 0
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c < 65 || c > 90) return null
    n = n * 26 + (c - 64)
  }
  return n - 1
}
function indexToCol(index) {
  let n = index + 1
  let s = ''
  while (n > 0) {
    const r = (n - 1) % 26
    s = String.fromCharCode(65 + r) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

// TSV/CSV parser simples (suficiente para colar do Sheets/Excel)
function detectDelimiter(text) {
  if (text.includes('\t')) return '\t'
  const comma = (text.match(/,/g) || []).length
  const semi = (text.match(/;/g) || []).length
  return semi > comma ? ';' : ','
}
function parseCSVLine(line, delim) {
  const out = []
  let cur = ''
  let inQ = false
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]
    if (ch === '"') {
      if (inQ && line[i + 1] === '"') { cur += '"'; i++ }
      else inQ = !inQ
    } else if (ch === delim && !inQ) {
      out.push(cur); cur = ''
    } else cur += ch
  }
  out.push(cur)
  return out
}
function parseTable(text) {
  const raw = (text ?? '').toString().replace(/\r/g, '').trim()
  if (!raw) return []
  const delim = detectDelimiter(raw)
  const lines = raw.split('\n').map(l => l.trimEnd()).filter(l => l.trim().length > 0)
  return lines.map(line => delim === '\t' ? line.split('\t') : parseCSVLine(line, delim))
}

function extractFirstBigNumberFromLine(line, minDigits) {
  const m = (line ?? '').toString().match(/\d+/g)
  if (!m) return ''
  let best = ''
  for (const cand of m) {
    if (cand.length >= minDigits && cand.length > best.length) best = cand
  }
  return best
}
function extractNameFromLine(line, normalizeOn) {
  let s = (line ?? '').toString()
  // tenta pegar conteúdo entre aspas, se houver
  const q = s.match(/"([^"]+)"/)
  if (q && q[1]) s = q[1]
  // remove números e símbolos
  s = s.replace(/\d+/g, ' ')
  // manter letras unicode e espaços
  s = s.replace(/[^\p{L}\s]/gu, ' ')
  s = s.replace(/\s+/g, ' ').trim()
  return normalizeText(s, normalizeOn)
}

function parsePanel1Blocks(panelText, statusTxt, lookaheadLines, minDigits, normalizeOn, digitsOnly, useEncontrado) {
  const lines = (panelText ?? '').toString().replace(/\r/g, '').split('\n')
    .map(l => l.trim())
    .filter(l => l.length > 0)

  const statusN = normalizeText(statusTxt, true)
  const out = []
  const pairs = new Set()

  for (let i = 0; i < lines.length; i++) {
    const L = normalizeText(lines[i], true)
    if (!L.includes(statusN)) continue

    // número logo abaixo (até 6 linhas)
    let num = ''
    let j = i + 1
    while (j < lines.length && (j - i) <= 6) {
      num = extractFirstBigNumberFromLine(lines[j], minDigits)
      if (num) break
      j++
    }
    if (!num) continue
    if (digitsOnly) num = onlyDigits(num)

    // nome: preferir após "Encontrado na outra lista por:"
    let nome = ''
    const end = Math.min(lines.length, j + 1 + lookaheadLines)

    if (useEncontrado) {
      for (let k = j + 1; k < end; k++) {
        const kk = normalizeText(lines[k], true)
        if (kk.includes('ENCONTRADO NA OUTRA LISTA POR')) {
          for (let t = k + 1; t < end; t++) {
            if (lines[t] && lines[t].trim()) {
              nome = extractNameFromLine(lines[t], normalizeOn)
              break
            }
          }
          break
        }
      }
    }

    // fallback: primeira linha que pareça nome
    if (!nome) {
      for (let k = j + 1; k < end; k++) {
        const cand = extractNameFromLine(lines[k], normalizeOn)
        if (cand && cand.length >= 10 && cand.includes(' ')) {
          nome = cand
          break
        }
      }
    }

    if (!nome) continue

    const key = `${num}|${nome}`
    if (!pairs.has(key)) {
      pairs.add(key)
      out.push({ num, nome, key, origem: `FIEL@linha${i + 1}` })
    }
  }

  return out
}

function parseNumberBR(value) {
  if (value === null || value === undefined) return 0
  let s = value.toString().trim()
  if (!s) return 0
  // remove espaços
  s = s.replace(/\s+/g, '')
  // se tiver R$ ou outros
  s = s.replace(/[^\d,.\-]/g, '')
  // caso 1: formato brasileiro 1.234,56
  if (s.includes(',') && s.includes('.')) {
    // assume . milhares e , decimal
    s = s.replace(/\./g, '').replace(',', '.')
  } else if (s.includes(',') && !s.includes('.')) {
    // 1234,56
    s = s.replace(',', '.')
  }
  const n = Number(s)
  return Number.isFinite(n) ? n : 0
}
function formatBR(n) {
  const fmt = new Intl.NumberFormat('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
  return fmt.format(n)
}

async function copyTableToClipboard(tableEl) {
  if (!tableEl) return

  // TSV (melhor para planilhas)
  const rows = Array.from(tableEl.querySelectorAll('tr'))
  const tsv = rows.map(tr => {
    const cells = Array.from(tr.querySelectorAll('th,td')).map(td => (td.innerText ?? '').replace(/\t/g, ' ').trim())
    return cells.join('\t')
  }).join('\n')

  // HTML com estilos inline p/ manter pintado onde suportar
  const clone = tableEl.cloneNode(true)
  clone.querySelectorAll('tr.match').forEach(tr => {
    tr.querySelectorAll('td').forEach(td => {
      td.style.background = '#cfe8ff'
      td.style.color = '#0b1220'
    })
  })
  const wrapper = document.createElement('div')
  wrapper.appendChild(clone)
  const html = wrapper.innerHTML

  try {
    await navigator.clipboard.write([
      new ClipboardItem({
        'text/plain': new Blob([tsv], { type: 'text/plain' }),
        'text/html': new Blob([html], { type: 'text/html' }),
      })
    ])
  } catch {
    await navigator.clipboard.writeText(tsv)
  }
}

export default function App() {
  const [panel1, setPanel1] = useState('')
  const [panel2, setPanel2] = useState('')

  const [statusTxt, setStatusTxt] = useState('FIEL')
  const [lookahead, setLookahead] = useState(20)
  const [minDigits, setMinDigits] = useState(6)
  const [normalizeOn, setNormalizeOn] = useState(true)
  const [digitsOnly, setDigitsOnly] = useState(true)
  const [useEncontrado, setUseEncontrado] = useState(true)

  const [numCol, setNumCol] = useState('A')
  const [nameCol, setNameCol] = useState('J')
  const [showTo, setShowTo] = useState('Z')
  const [hasHeader, setHasHeader] = useState(true)
  const [fallbackRowScan, setFallbackRowScan] = useState(false)

  const [pairs, setPairs] = useState([])
  const [rows, setRows] = useState([])
  const [matches, setMatches] = useState([])
  const [sumU, setSumU] = useState(0)

  // coluna U = 21 (1-based) => index 20 (0-based) na planilha original
  const U_INDEX = 20

  const stats = useMemo(() => {
    const totalRows = rows.length ? (hasHeader ? Math.max(0, rows.length - 1) : rows.length) : 0
    const painted = matches.filter(Boolean).length
    return { totalRows, painted }
  }, [rows, matches, hasHeader])

  function clearAll() {
    setPanel1('')
    setPanel2('')
    setPairs([])
    setRows([])
    setMatches([])
    setSumU(0)
  }

  function run() {
    const errs = []
    if (!panel1.trim()) errs.push('Cole o Painel 1 (com FIEL).')
    if (!panel2.trim()) errs.push('Cole a Planilha 2.')
    const showToIdx = colToIndex(showTo)
    if (showToIdx === null) errs.push('Coluna "Mostrar até" inválida (ex.: Z).')
    const nIdx = colToIndex(numCol)
    const nmIdx = colToIndex(nameCol)

    if (errs.length) {
      alert(errs.join('\n'))
      return
    }

    // 1) extrai pares do Painel 1
    const extracted = parsePanel1Blocks(panel1, statusTxt, lookahead, minDigits, normalizeOn, digitsOnly, useEncontrado)
    const keySet = new Set(extracted.map(p => p.key))
    setPairs(extracted)

    // 2) parse planilha 2
    const parsed = parseTable(panel2)
    if (!parsed.length) {
      alert('Planilha 2 vazia/ilegível.')
      return
    }
    setRows(parsed)

    const body = hasHeader ? parsed.slice(1) : parsed
    const m = []
    // Soma em centavos inteiros para evitar diferença de centavos (ponto flutuante)
    let sumCents = 0

    for (const r of body) {
      let num = ''
      let nome = ''

      if (nIdx !== null && r[nIdx] !== undefined) num = String(r[nIdx] ?? '')
      if (nmIdx !== null && r[nmIdx] !== undefined) nome = String(r[nmIdx] ?? '')

      // fallback opcional: varrer linha inteira
      if (fallbackRowScan && (!num || !nome)) {
        const rowText = r.join(' ')
        if (!num) num = extractFirstBigNumberFromLine(rowText, minDigits)
        if (!nome) nome = extractNameFromLine(rowText, normalizeOn)
      }

      num = digitsOnly ? onlyDigits(num) : normalizeText(num, true)
      if (digitsOnly) num = onlyDigits(num)
      nome = normalizeText(nome, normalizeOn)

      const key = (num && nome) ? `${num}|${nome}` : ''
      const ok = !!(key && keySet.has(key))
      m.push(ok)

      if (ok) {
        const uVal = r[U_INDEX]
        const n = parseNumberBR(uVal)
        // Converte para centavos e arredonda
        sumCents += Math.round(n * 100)
      }
    }

    setMatches(m)
    setSumU(sumCents / 100)
  }

  const showToIdx = useMemo(() => colToIndex(showTo) ?? 25, [showTo])
  const maxCols = useMemo(() => {
    if (!rows.length) return (showToIdx + 1)
    const len = Math.max(...rows.map(r => r.length))
    return Math.min(showToIdx + 1, Math.max(len, 1))
  }, [rows, showToIdx])

  const headerRow = hasHeader && rows.length ? rows[0] : null
  const bodyRows = rows.length ? (hasHeader ? rows.slice(1) : rows) : []

  return (
    <>
      <div className="header">
        <div className="container" style={{padding:0}}>
          <h1 className="h1">Vasculhar e Pintar — (FIEL do Painel 1) → Planilha 2</h1>
          <p className="sub">
            Pinta a linha inteira quando achar correspondência (Número + Nome). Coloca 🍄 na frente. Soma a coluna U apenas das linhas pintadas.
            <span style={{marginLeft: 10}} className="badge">Soma U (pintadas): {formatBR(sumU)}</span>
          </p>
        </div>
      </div>

      <div className="container">
        <div className="grid">
          <section className="card">
            <h2>1) Colagem do Painel (com FIEL)</h2>
            <p className="hint">Cole o painel em blocos: “FIEL” → número embaixo → “Encontrado na outra lista por:” → nome.</p>

            <div className="row">
              <div className="field">
                <label>Texto de status</label>
                <input value={statusTxt} onChange={e => setStatusTxt(e.target.value)} />
              </div>
              <div className="field">
                <label>Janela p/ achar nome (linhas)</label>
                <input type="number" min={3} value={lookahead} onChange={e => setLookahead(Number(e.target.value || 20))} />
              </div>
              <div className="field">
                <label>Mínimo dígitos do número</label>
                <input type="number" min={1} value={minDigits} onChange={e => setMinDigits(Number(e.target.value || 6))} />
              </div>
            </div>

            <div className="checks">
              <div className="check">
                <input type="checkbox" checked={normalizeOn} onChange={e => setNormalizeOn(e.target.checked)} />
                <span>Normalizar nomes (maiusc/sem acento/trim)</span>
              </div>
              <div className="check">
                <input type="checkbox" checked={digitsOnly} onChange={e => setDigitsOnly(e.target.checked)} />
                <span>Número: manter só dígitos</span>
              </div>
              <div className="check">
                <input type="checkbox" checked={useEncontrado} onChange={e => setUseEncontrado(e.target.checked)} />
                <span>Preferir “Encontrado na outra lista por:”</span>
              </div>
            </div>

            <textarea value={panel1} onChange={e => setPanel1(e.target.value)} placeholder="Cole aqui o Painel 1" />
          </section>

          <section className="card">
            <h2>2) Colagem da Planilha (Lista)</h2>
            <p className="hint">Cole a planilha. Padrão: Número em A, Nome em J. Coluna U é somada apenas nas linhas pintadas.</p>

            <div className="row">
              <div className="field">
                <label>Coluna do Número</label>
                <input value={numCol} onChange={e => setNumCol(e.target.value)} />
              </div>
              <div className="field">
                <label>Coluna do Nome</label>
                <input value={nameCol} onChange={e => setNameCol(e.target.value)} />
              </div>
              <div className="field">
                <label>Mostrar até coluna</label>
                <input value={showTo} onChange={e => setShowTo(e.target.value)} />
              </div>
            </div>

            <div className="checks">
              <div className="check">
                <input type="checkbox" checked={hasHeader} onChange={e => setHasHeader(e.target.checked)} />
                <span>Primeira linha é cabeçalho</span>
              </div>
              <div className="check">
                <input type="checkbox" checked={fallbackRowScan} onChange={e => setFallbackRowScan(e.target.checked)} />
                <span>Se A/J vazios, vasculhar linha inteira</span>
              </div>
            </div>

            <textarea value={panel2} onChange={e => setPanel2(e.target.value)} placeholder="Cole aqui a Planilha 2 (TSV do Sheets/Excel)" />

            <div className="btnbar">
              <button onClick={run}>Vasculhar e Pintar</button>
              <button className="secondary" onClick={clearAll}>Limpar</button>
            </div>

            <div className="stats">
              <div className="pill">Pares extraídos: <strong className={pairs.length ? 'ok' : 'warn'}>{pairs.length}</strong></div>
              <div className="pill">Linhas na planilha: <strong>{stats.totalRows}</strong></div>
              <div className="pill">Linhas pintadas: <strong className={stats.painted ? 'ok' : 'warn'}>{stats.painted}</strong></div>
              <div className="pill">Soma U (pintadas): <strong className={stats.painted ? 'ok' : 'warn'}>{formatBR(sumU)}</strong></div>
            </div>
          </section>
        </div>

        {(rows.length > 0) && (
          <div className="split">
            <section className="out">
              <div className="outheader">
                <div style={{display:'flex', gap:10, alignItems:'center', flexWrap:'wrap'}}>
                  <strong>Resultado (Planilha 2 pintada)</strong>
                  <span className="badge">{stats.painted} linhas pintadas</span>
                  <span className="badge">Soma U: {formatBR(sumU)}</span>
                </div>

                <div style={{display:'flex', gap:10, alignItems:'center', flexWrap:'wrap'}}>
                  <div className="small">Linhas encontradas ficam em azul claro; 🍄 aparece na 1ª coluna.</div>
                  <button
                    className="secondary"
                    onClick={() => copyTableToClipboard(document.getElementById('outTable'))}
                    disabled={!rows.length}
                    type="button"
                  >
                    Copiar (Ctrl+C)
                  </button>
                </div>
              </div>

              <div className="mini" tabIndex={0} onKeyDown={(e) => {
                const key = e.key?.toLowerCase()
                if ((e.ctrlKey || e.metaKey) && key === 'c') {
                  e.preventDefault()
                  copyTableToClipboard(document.getElementById('outTable'))
                }
              }}>
                <table id="outTable">
                  <thead>
                    <tr>
                      <th>MARIO</th>
                      {Array.from({length: maxCols}).map((_, c) => (
                        <th key={c}>
                          {(headerRow && (headerRow[c] ?? '').toString().trim()) ? (headerRow[c] ?? '').toString().trim() : indexToCol(c)}
                        </th>
                      ))}
                    </tr>
                  </thead>

                  <tbody>
                    {bodyRows.map((r, i) => (
                      <tr key={i} className={matches[i] ? 'match' : ''}>
                        <td>{matches[i] ? '🍄' : ''}</td>
                        {Array.from({length: maxCols}).map((_, c) => (
                          <td key={c}>{(r[c] ?? '').toString()}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>

                  <tfoot>
                    <tr>
                      <td></td>
                      <td colSpan={Math.max(1, maxCols - 1)}>
                        Soma (coluna U) apenas das linhas pintadas:
                        <span style={{marginLeft: 8}} className="badge">{formatBR(sumU)}</span>
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>

            <section className="out">
              <div className="outheader">
                <div style={{display:'flex', gap:10, alignItems:'center', flexWrap:'wrap'}}>
                  <strong>DEBUG (pares extraídos do Painel 1)</strong>
                  <span className="badge">{pairs.length} pares</span>
                </div>
                <div className="small">Se o par estiver errado aqui, não vai pintar.</div>
              </div>

              <div className="mini">
                <table>
                  <thead>
                    <tr>
                      <th>#</th>
                      <th>Número</th>
                      <th>Nome</th>
                      <th>Chave</th>
                      <th>Origem</th>
                    </tr>
                  </thead>
                  <tbody>
                    {pairs.map((p, idx) => (
                      <tr key={p.key}>
                        <td>{idx + 1}</td>
                        <td>{p.num}</td>
                        <td>{p.nome}</td>
                        <td style={{fontFamily:'ui-monospace, Menlo, Consolas, monospace'}}>{p.key}</td>
                        <td>{p.origem}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        )}
      </div>
    </>
  )
}
