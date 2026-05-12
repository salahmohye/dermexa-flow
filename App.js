import React, { useState, useEffect, useCallback, useRef } from 'react'
import * as XLSX from 'xlsx'
import { supabase, BOSTA_TEMPLATE_URL } from './supabase'
import { processOrders, today } from './processor'

// ============ ICONS ============
const Icon = ({ name, size = 20 }) => {
  const icons = {
    upload: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="16 16 12 12 8 16"/><line x1="12" y1="12" x2="12" y2="21"/><path d="M20.39 18.39A5 5 0 0 0 18 9h-1.26A8 8 0 1 0 3 16.3"/></svg>,
    check: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><polyline points="20 6 9 17 4 12"/></svg>,
    download: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>,
    zap: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></svg>,
    refresh: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="23 4 23 10 17 10"/><polyline points="1 20 1 14 7 14"/><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0 0 20.49 15"/></svg>,
    settings: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>,
    plus: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>,
    trash: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>,
    x: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>,
    file: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>,
    truck: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><rect x="1" y="3" width="15" height="13"/><polygon points="16 8 20 8 23 11 23 16 16 16 16 8"/><circle cx="5.5" cy="18.5" r="2.5"/><circle cx="18.5" cy="18.5" r="2.5"/></svg>,
    phone: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07A19.5 19.5 0 0 1 4.69 12a19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 3.6 1.3h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L7.91 9a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z"/></svg>,
    globe: <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="10"/><line x1="2" y1="12" x2="22" y2="12"/><path d="M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/></svg>,
  }
  return icons[name] || null
}

// ============ PARSE EXCEL ============
function parseExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'binary' })
        let sheetName = wb.SheetNames[0]
        if (wb.SheetNames.includes('Deliveries')) sheetName = 'Deliveries'
        const ws = wb.Sheets[sheetName]
        const data = XLSX.utils.sheet_to_json(ws, { defval: '' })
        resolve(data)
      } catch (err) { reject(err) }
    }
    reader.readAsBinaryString(file)
  })
}

// ============ DOWNLOAD HELPERS ============
function downloadSheet(data, filename) {
  const ws = XLSX.utils.json_to_sheet(data)
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1')
  XLSX.writeFile(wb, filename)
}

function downloadBostaSheets(bostaRows) {
  const CHUNK = 500
  for (let i = 0; i < bostaRows.length; i += CHUNK) {
    const chunk = bostaRows.slice(i, i + CHUNK)
    const sheetNum = Math.floor(i / CHUNK) + 1
    // Map to readable column names
    const mapped = chunk.map(r => ({
      'اسم العميل': r.col1_name,
      'تليفون': r.col2_phone,
      'تليفون ثاني': r.col3_phone2,
      'المدينة': r.col4_city,
      'المنطقة': r.col5_area,
      'العنوان': r.col6_address,
      'علامة مميزة': r.col7_landmark,
      'ملاحظات': r.col10_notes,
      'قيمة التحصيل': r.col12_cash,
      'عدد القطع': r.col13_qty,
      'وصف الشحنة': r.col14_desc,
      'مرجع الطلب': r.col15_ref,
    }))
    setTimeout(() => downloadSheet(mapped, `bosta_sheet${sheetNum}_${today()}.xlsx`), sheetNum * 300)
  }
}

// ============ UPLOAD ZONE COMPONENT ============
function UploadZone({ label, sublabel, icon, onFile, loaded, filename, color, optional }) {
  const [dragging, setDragging] = useState(false)
  const inputRef = useRef()

  const handleDrop = useCallback((e) => {
    e.preventDefault()
    setDragging(false)
    const file = e.dataTransfer.files[0]
    if (file) onFile(file)
  }, [onFile])

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
        <span style={{ fontSize: 12, fontWeight: 600, color: '#94a3b8' }}>{label}</span>
        {optional && <span style={{ fontSize: 10, color: '#475569', background: '#1e293b', padding: '2px 8px', borderRadius: 20 }}>optional</span>}
      </div>
      <div
        onClick={() => inputRef.current?.click()}
        onDragOver={e => { e.preventDefault(); setDragging(true) }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
        style={{
          border: `2px dashed ${loaded ? color : dragging ? color : '#334155'}`,
          borderStyle: loaded ? 'solid' : 'dashed',
          background: loaded ? `${color}10` : dragging ? `${color}08` : '#0f172a',
          borderRadius: 16,
          padding: '24px 16px',
          textAlign: 'center',
          cursor: 'pointer',
          transition: 'all 0.25s',
          minHeight: 120,
          display: 'flex',
          flexDirection: 'column',
          alignItems: 'center',
          justifyContent: 'center',
          gap: 8,
        }}
      >
        <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }} onChange={e => e.target.files[0] && onFile(e.target.files[0])} />
        <div style={{ fontSize: 28 }}>{loaded ? '✅' : icon}</div>
        <div style={{ fontSize: 12, fontWeight: 600, color: loaded ? color : '#94a3b8' }}>
          {loaded ? filename : sublabel}
        </div>
        {!loaded && <div style={{ fontSize: 10, color: '#475569', fontFamily: 'monospace' }}>XLSX / CSV • drag & drop</div>}
      </div>
    </div>
  )
}

// ============ STAT CARD ============
function StatCard({ label, value, color, bg }) {
  return (
    <div style={{ background: bg || '#0f172a', border: '1px solid #1e293b', borderRadius: 14, padding: '14px 16px', textAlign: 'center' }}>
      <div style={{ fontFamily: 'monospace', fontSize: 22, fontWeight: 700, color, lineHeight: 1, marginBottom: 4 }}>
        {value?.toLocaleString() ?? '—'}
      </div>
      <div style={{ fontSize: 10, color: '#64748b', fontWeight: 500 }}>{label}</div>
    </div>
  )
}

// ============ MAIN APP ============
export default function App() {
  const [tab, setTab] = useState('process') // process | mapping
  const [websiteFile, setWebsiteFile] = useState(null)
  const [ccFile, setCcFile] = useState(null)
  const [bostaFile, setBostaFile] = useState(null)
  const [websiteData, setWebsiteData] = useState(null)
  const [ccData, setCcData] = useState(null)
  const [bostaData, setBostaData] = useState(null)
  const [mapping, setMapping] = useState({})
  const [results, setResults] = useState(null)
  const [processing, setProcessing] = useState(false)
  const [processStep, setProcessStep] = useState(0)
  const [logs, setLogs] = useState([{ type: 'info', msg: 'System ready — upload files to begin' }])
  const [mapFrom, setMapFrom] = useState('')
  const [mapTo, setMapTo] = useState('')
  const [toast, setToast] = useState(null)

  const addLog = useCallback((type, msg) => {
    setLogs(prev => [...prev.slice(-50), { type, msg, time: new Date().toLocaleTimeString() }])
  }, [])

  const showToast = useCallback((msg, type = 'success') => {
    setToast({ msg, type })
    setTimeout(() => setToast(null), 3000)
  }, [])

  // Load mapping from Supabase on mount
  useEffect(() => {
    loadMapping()
  }, [])

  async function loadMapping() {
    try {
      const { data, error } = await supabase.from('status_mapping').select('*')
      if (error) throw error
      const dict = {}
      if (data) data.forEach(r => { dict[r.original] = r.normalized })
      // Merge with defaults
      setMapping({ ...DEFAULT_MAPPING, ...dict })
      addLog('info', `Mapping loaded: ${Object.keys(dict).length} custom rules`)
    } catch (err) {
      setMapping(DEFAULT_MAPPING)
      addLog('warn', 'Using default mapping (Supabase not connected)')
    }
  }

  async function handleFile(file, type) {
    try {
      const data = await parseExcel(file)
      if (type === 'website') { setWebsiteData(data); setWebsiteFile(file.name); addLog('ok', `Website: ${data.length} orders loaded`) }
      if (type === 'cc') { setCcData(data); setCcFile(file.name); addLog('ok', `Call Center: ${data.length} records`) }
      if (type === 'bosta') { setBostaData(data); setBostaFile(file.name); addLog('ok', `Bosta: ${data.length} shipments`) }
    } catch (err) {
      addLog('error', `Failed to read: ${file.name}`)
      showToast('Failed to read file', 'error')
    }
  }

  async function runProcess() {
    if (!websiteData) return
    setProcessing(true)
    setProcessStep(0)
    setResults(null)

    const steps = ['Loading data', 'Standardizing CC statuses', 'Processing Bosta feedback', 'Conflict resolution', 'Generating outputs']

    for (let i = 0; i < steps.length; i++) {
      await new Promise(r => setTimeout(r, 400))
      setProcessStep(i + 1)
      addLog('info', steps[i])
    }

    try {
      const output = processOrders({ websiteData, ccData, bostaData, mappingDict: mapping })
      setResults(output)
      addLog('ok', `Done! Changed: ${output.stats.changed} | Pending: ${output.stats['قيد المراجعة']} | Delivering: ${output.stats['جاري التوصيل']}`)
      showToast(`✅ Processing complete — ${output.stats.changed} orders updated`)

      // Log to Supabase
      try {
        await supabase.from('run_history').insert({
          total: output.stats.total,
          changed: output.stats.changed,
          pending: output.stats['قيد المراجعة'],
          delivering: output.stats['جاري التوصيل'],
          completed: output.stats['مكتمل'],
          returned: output.stats['مرتجع'],
          cancelled: output.stats['ملغي'],
        })
      } catch (_) {}
    } catch (err) {
      addLog('error', `Processing failed: ${err.message}`)
      showToast('Processing failed', 'error')
    }

    setProcessing(false)
  }

  async function saveMapping(from, to) {
    if (!from || !to) return
    const newMapping = { ...mapping, [from]: to }
    setMapping(newMapping)
    try {
      await supabase.from('status_mapping').upsert({ original: from, normalized: to })
      addLog('ok', `Mapping saved: "${from}" → "${to}"`)
      showToast('Mapping saved ✅')
    } catch (err) {
      addLog('warn', 'Saved locally only (Supabase error)')
    }
    setMapFrom(''); setMapTo('')
  }

  async function deleteMapping(key) {
    const newMapping = { ...mapping }
    delete newMapping[key]
    setMapping(newMapping)
    try {
      await supabase.from('status_mapping').delete().eq('original', key)
    } catch (_) {}
  }

  const websiteStats = websiteData ? (() => {
    const counts = {}
    websiteData.forEach(r => { const s = r['حالة الطلب'] || '?'; counts[s] = (counts[s] || 0) + 1 })
    return counts
  })() : null

  return (
    <div style={{ minHeight: '100vh', background: 'linear-gradient(135deg, #020617 0%, #0a0f1e 50%, #020617 100%)', color: '#e2e8f0', fontFamily: "'Inter', -apple-system, sans-serif", direction: 'ltr' }}>

      {/* Toast */}
      {toast && (
        <div style={{
          position: 'fixed', bottom: 24, left: '50%', transform: 'translateX(-50%)',
          background: toast.type === 'error' ? '#7f1d1d' : '#14532d',
          border: `1px solid ${toast.type === 'error' ? '#ef4444' : '#22c55e'}`,
          color: toast.type === 'error' ? '#fca5a5' : '#86efac',
          padding: '12px 24px', borderRadius: 12, fontSize: 13, fontWeight: 600,
          zIndex: 999, whiteSpace: 'nowrap', boxShadow: '0 20px 40px rgba(0,0,0,0.5)'
        }}>
          {toast.msg}
        </div>
      )}

      <div style={{ maxWidth: 1080, margin: '0 auto', padding: '24px 16px' }}>

        {/* Header */}
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 32, flexWrap: 'wrap', gap: 12 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 14 }}>
            <div style={{
              width: 44, height: 44, borderRadius: 14,
              background: 'linear-gradient(135deg, #6366f1, #8b5cf6)',
              display: 'flex', alignItems: 'center', justifyContent: 'center',
              boxShadow: '0 0 24px rgba(99,102,241,0.4)', flexShrink: 0
            }}>
              <Icon name="zap" size={22} />
            </div>
            <div>
              <div style={{ fontSize: 20, fontWeight: 800, letterSpacing: '-0.5px' }}>
                Dermexa <span style={{ color: '#6366f1' }}>Flow</span>
              </div>
              <div style={{ fontSize: 11, color: '#475569', letterSpacing: 1 }}>ORDER AUTOMATION</div>
            </div>
          </div>

          <div style={{ display: 'flex', gap: 8 }}>
            {['process', 'mapping'].map(t => (
              <button key={t} onClick={() => setTab(t)} style={{
                padding: '8px 18px', borderRadius: 10, border: 'none',
                background: tab === t ? '#6366f1' : '#1e293b',
                color: tab === t ? '#fff' : '#94a3b8',
                fontSize: 13, fontWeight: 600, cursor: 'pointer',
                transition: 'all 0.2s',
              }}>
                {t === 'process' ? '⚡ Process' : '⚙️ Mapping'}
              </button>
            ))}
          </div>
        </div>

        {tab === 'process' ? (
          <>
            {/* Upload Section */}
            <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 20, padding: 24, marginBottom: 16 }}>
              <div style={{ fontSize: 11, fontWeight: 700, color: '#475569', letterSpacing: 2, marginBottom: 20, textTransform: 'uppercase' }}>
                01 — Upload Files
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: 16 }}>
                <UploadZone label="Website Master Sheet" sublabel="Total orders from website" icon="📊" color="#6366f1" onFile={f => handleFile(f, 'website')} loaded={!!websiteFile} filename={websiteFile} />
                <UploadZone label="Call Center Feedback" sublabel="Daily telesales sheet" icon="📞" color="#f59e0b" onFile={f => handleFile(f, 'cc')} loaded={!!ccFile} filename={ccFile} optional />
                <UploadZone label="Bosta Feedback" sublabel="Tracking export from Bosta" icon="🚚" color="#10b981" onFile={f => handleFile(f, 'bosta')} loaded={!!bostaFile} filename={bostaFile} optional />
              </div>

              {/* Stats */}
              {websiteStats && (
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(100px, 1fr))', gap: 8, marginTop: 20 }}>
                  <StatCard label="Total" value={websiteData?.length} color="#6366f1" />
                  <StatCard label="Pending" value={websiteStats['قيد المراجعة']} color="#a78bfa" />
                  <StatCard label="Delivering" value={websiteStats['جاري التوصيل']} color="#f59e0b" />
                  <StatCard label="Completed" value={websiteStats['مكتمل']} color="#10b981" />
                  <StatCard label="Returned" value={websiteStats['مرتجع']} color="#ef4444" />
                  <StatCard label="Cancelled" value={websiteStats['ملغي']} color="#64748b" />
                </div>
              )}
            </div>

            {/* Process Button */}
            <div style={{ textAlign: 'center', padding: '20px 0' }}>
              <button
                onClick={runProcess}
                disabled={!websiteData || processing}
                style={{
                  background: websiteData && !processing ? 'linear-gradient(135deg, #6366f1, #8b5cf6)' : '#1e293b',
                  color: websiteData && !processing ? '#fff' : '#475569',
                  border: 'none', padding: '14px 48px', borderRadius: 14,
                  fontSize: 15, fontWeight: 700, cursor: websiteData && !processing ? 'pointer' : 'not-allowed',
                  transition: 'all 0.3s',
                  boxShadow: websiteData && !processing ? '0 4px 24px rgba(99,102,241,0.35)' : 'none',
                  display: 'inline-flex', alignItems: 'center', gap: 10,
                }}
              >
                <Icon name="zap" size={18} />
                {processing ? 'Processing...' : 'Run Processing Engine'}
              </button>
            </div>

            {/* Progress */}
            {processing && (
              <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 20, padding: 24, marginBottom: 16 }}>
                <div style={{ height: 4, background: '#1e293b', borderRadius: 100, overflow: 'hidden', marginBottom: 16 }}>
                  <div style={{ height: '100%', background: 'linear-gradient(90deg, #6366f1, #8b5cf6)', borderRadius: 100, width: `${(processStep / 5) * 100}%`, transition: 'width 0.4s' }} />
                </div>
                {['Loading data', 'Standardizing statuses', 'Processing Bosta', 'Conflict resolution', 'Generating outputs'].map((s, i) => (
                  <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 10, padding: '4px 0', fontSize: 12, color: processStep > i ? '#10b981' : processStep === i ? '#6366f1' : '#334155' }}>
                    <div style={{ width: 6, height: 6, borderRadius: '50%', background: 'currentColor', flexShrink: 0 }} />
                    {s}
                    {processStep > i && <span style={{ marginRight: 'auto', marginLeft: 4 }}>✓</span>}
                  </div>
                ))}
              </div>
            )}

            {/* Results */}
            {results && (
              <>
                <div style={{ fontSize: 11, fontWeight: 700, color: '#475569', letterSpacing: 2, marginBottom: 16, textTransform: 'uppercase' }}>
                  03 — Download Outputs
                </div>

                {/* Updated stats */}
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(100px, 1fr))', gap: 8, marginBottom: 16 }}>
                  <StatCard label="Total" value={results.stats.total} color="#6366f1" />
                  <StatCard label="Changed" value={results.stats.changed} color="#f59e0b" />
                  <StatCard label="Pending" value={results.stats['قيد المراجعة']} color="#a78bfa" />
                  <StatCard label="Delivering" value={results.stats['جاري التوصيل']} color="#22d3ee" />
                  <StatCard label="Completed" value={results.stats['مكتمل']} color="#10b981" />
                  <StatCard label="Cancelled" value={results.stats['ملغي']} color="#64748b" />
                </div>

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: 12 }}>

                  {/* Call Center */}
                  <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 18, padding: 20 }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 12 }}>
                      <div style={{ width: 36, height: 36, borderRadius: 10, background: 'rgba(167,139,250,0.15)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#a78bfa' }}>
                        <Icon name="phone" size={18} />
                      </div>
                      <div>
                        <div style={{ fontSize: 13, fontWeight: 700 }}>Call Center</div>
                        <div style={{ fontSize: 10, color: '#475569' }}>New pending orders to call</div>
                      </div>
                    </div>
                    <div style={{ fontSize: 24, fontWeight: 800, color: '#a78bfa', marginBottom: 4, fontFamily: 'monospace' }}>
                      {results.ccOutput.length.toLocaleString()}
                    </div>
                    <div style={{ fontSize: 10, color: '#475569', marginBottom: 16 }}>orders • Website format</div>
                    <button onClick={() => { downloadSheet(results.ccOutput, `callcenter_${today()}.xlsx`); showToast('⬇️ Downloading...') }}
                      style={{ width: '100%', background: 'rgba(167,139,250,0.15)', border: '1px solid rgba(167,139,250,0.3)', color: '#a78bfa', padding: '10px', borderRadius: 10, fontSize: 13, fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8 }}>
                      <Icon name="download" size={16} /> Download
                    </button>
                  </div>

                  {/* Bosta */}
                  <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 18, padding: 20 }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 12 }}>
                      <div style={{ width: 36, height: 36, borderRadius: 10, background: 'rgba(34,211,238,0.15)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#22d3ee' }}>
                        <Icon name="truck" size={18} />
                      </div>
                      <div>
                        <div style={{ fontSize: 13, fontWeight: 700 }}>Bosta Upload</div>
                        <div style={{ fontSize: 10, color: '#475569' }}>Delivering orders • Bosta format</div>
                      </div>
                    </div>
                    <div style={{ fontSize: 24, fontWeight: 800, color: '#22d3ee', marginBottom: 4, fontFamily: 'monospace' }}>
                      {results.bostaOutput.length.toLocaleString()}
                    </div>
                    <div style={{ fontSize: 10, color: '#475569', marginBottom: 16 }}>orders • {Math.ceil(results.bostaOutput.length / 500)} sheet(s) • 500 per sheet</div>
                    <button onClick={() => { downloadBostaSheets(results.bostaOutput); showToast('⬇️ Downloading Bosta sheets...') }}
                      style={{ width: '100%', background: 'rgba(34,211,238,0.15)', border: '1px solid rgba(34,211,238,0.3)', color: '#22d3ee', padding: '10px', borderRadius: 10, fontSize: 13, fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8 }}>
                      <Icon name="download" size={16} /> Download All Sheets
                    </button>
                  </div>

                  {/* Website Sync */}
                  <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 18, padding: 20 }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 12 }}>
                      <div style={{ width: 36, height: 36, borderRadius: 10, background: 'rgba(16,185,129,0.15)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#10b981' }}>
                        <Icon name="refresh" size={18} />
                      </div>
                      <div>
                        <div style={{ fontSize: 13, fontWeight: 700 }}>Website Sync</div>
                        <div style={{ fontSize: 10, color: '#475569' }}>Changed orders only (Delta)</div>
                      </div>
                    </div>
                    <div style={{ fontSize: 24, fontWeight: 800, color: '#10b981', marginBottom: 4, fontFamily: 'monospace' }}>
                      {results.syncOutput.length.toLocaleString()}
                    </div>
                    <div style={{ fontSize: 10, color: '#475569', marginBottom: 16 }}>changed orders • upload to website</div>
                    <button onClick={() => { downloadSheet(results.syncOutput, `website_sync_${today()}.xlsx`); showToast('⬇️ Downloading...') }}
                      style={{ width: '100%', background: 'rgba(16,185,129,0.15)', border: '1px solid rgba(16,185,129,0.3)', color: '#10b981', padding: '10px', borderRadius: 10, fontSize: 13, fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8 }}>
                      <Icon name="download" size={16} /> Download
                    </button>
                  </div>

                </div>

                {/* Reset */}
                <div style={{ textAlign: 'center', marginTop: 20 }}>
                  <button onClick={() => { setResults(null); setWebsiteData(null); setCcData(null); setBostaData(null); setWebsiteFile(null); setCcFile(null); setBostaFile(null); addLog('info', 'Reset complete') }}
                    style={{ background: 'transparent', border: '1px solid #334155', color: '#64748b', padding: '8px 24px', borderRadius: 10, fontSize: 12, cursor: 'pointer' }}>
                    🔁 Reset & Start Over
                  </button>
                </div>
              </>
            )}

            {/* Log */}
            <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 16, overflow: 'hidden', marginTop: 16 }}>
              <div style={{ padding: '10px 16px', borderBottom: '1px solid #1e293b', fontSize: 10, color: '#475569', fontFamily: 'monospace', display: 'flex', alignItems: 'center', gap: 8 }}>
                <div style={{ width: 6, height: 6, borderRadius: '50%', background: '#10b981', animation: 'pulse 2s infinite' }} />
                SYSTEM LOG
              </div>
              <div style={{ padding: '10px 16px', maxHeight: 140, overflowY: 'auto', fontFamily: 'monospace', fontSize: 11 }}>
                {logs.map((l, i) => (
                  <div key={i} style={{ display: 'flex', gap: 10, lineHeight: 2 }}>
                    <span style={{ color: '#334155', minWidth: 60 }}>{l.time || '00:00'}</span>
                    <span style={{ color: l.type === 'ok' ? '#10b981' : l.type === 'error' ? '#ef4444' : l.type === 'warn' ? '#f59e0b' : '#6366f1', minWidth: 40 }}>
                      {l.type?.toUpperCase()}
                    </span>
                    <span style={{ color: '#64748b' }}>{l.msg}</span>
                  </div>
                ))}
              </div>
            </div>
          </>
        ) : (
          /* MAPPING TAB */
          <div style={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: 20, padding: 24 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: '#475569', letterSpacing: 2, marginBottom: 20, textTransform: 'uppercase' }}>
              Status Mapping Dictionary
            </div>
            <p style={{ fontSize: 12, color: '#64748b', marginBottom: 20, lineHeight: 1.7 }}>
              Define how call center statuses get normalized. Changes are saved to Supabase and shared with the entire team.
            </p>

            {/* Add new */}
            <div style={{ display: 'flex', gap: 8, marginBottom: 20, flexWrap: 'wrap' }}>
              <input value={mapFrom} onChange={e => setMapFrom(e.target.value)} placeholder="Original status (e.g. جار التوصل)" style={{ flex: 1, minWidth: 160, background: '#1e293b', border: '1px solid #334155', borderRadius: 10, padding: '10px 14px', color: '#e2e8f0', fontSize: 13, outline: 'none', fontFamily: 'inherit' }} />
              <input value={mapTo} onChange={e => setMapTo(e.target.value)} placeholder="Maps to (e.g. جاري التوصيل)" style={{ flex: 1, minWidth: 160, background: '#1e293b', border: '1px solid #334155', borderRadius: 10, padding: '10px 14px', color: '#e2e8f0', fontSize: 13, outline: 'none', fontFamily: 'inherit' }} />
              <button onClick={() => saveMapping(mapFrom.trim(), mapTo.trim())} style={{ background: '#6366f1', color: '#fff', border: 'none', padding: '10px 20px', borderRadius: 10, fontSize: 13, fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 6, whiteSpace: 'nowrap' }}>
                <Icon name="plus" size={14} /> Add Rule
              </button>
            </div>

            {/* Table */}
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
                <thead>
                  <tr>
                    {['Original Status', 'Maps To', ''].map(h => (
                      <th key={h} style={{ textAlign: 'left', padding: '8px 12px', background: '#1e293b', borderBottom: '1px solid #334155', color: '#64748b', fontWeight: 600 }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {Object.entries(mapping).map(([from, to]) => (
                    <tr key={from} style={{ borderBottom: '1px solid #1e293b' }}>
                      <td style={{ padding: '8px 12px' }}>
                        <code style={{ background: '#1e293b', padding: '2px 8px', borderRadius: 6, fontSize: 11, color: '#94a3b8' }}>{from}</code>
                      </td>
                      <td style={{ padding: '8px 12px' }}>
                        <code style={{ background: '#1e293b', padding: '2px 8px', borderRadius: 6, fontSize: 11, color: '#10b981' }}>{to}</code>
                      </td>
                      <td style={{ padding: '8px 12px' }}>
                        <button onClick={() => deleteMapping(from)} style={{ background: 'transparent', border: 'none', color: '#ef4444', cursor: 'pointer', padding: '2px 6px' }}>
                          <Icon name="x" size={14} />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{ marginTop: 12, fontSize: 11, color: '#334155', fontFamily: 'monospace' }}>
              {Object.keys(mapping).length} rules total • synced to Supabase
            </div>
          </div>
        )}

      </div>
      <style>{`
        @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.4} }
        * { scrollbar-width: thin; scrollbar-color: #334155 transparent; }
        *::-webkit-scrollbar { width: 4px; height: 4px; }
        *::-webkit-scrollbar-thumb { background: #334155; border-radius: 4px; }
        button:hover { opacity: 0.9; }
        input:focus { border-color: #6366f1 !important; }
      `}</style>
    </div>
  )
}

// Default mapping dict
const DEFAULT_MAPPING = {
  'جارى التوصيل': 'جاري التوصيل', 'جار التوصيل': 'جاري التوصيل',
  'جاوي التوصيل': 'جاري التوصيل', 'جاريالتوصيل': 'جاري التوصيل',
  'جاري توصيل': 'جاري التوصيل', 'جري التوصيل': 'جاري التوصيل',
  'جار التواصل': 'جاري التوصيل', 'جاري التواصل': 'جاري التوصيل',
  'جاري التواصيل': 'جاري التوصيل', 'جاري التسليم': 'جاري التوصيل',
  'جار المراجعه': 'جاري التوصيل', 'متكرر جاري التوصيل': 'جاري التوصيل',
  'تم التوصيل': 'مكتمل', 'تم التسليم': 'مكتمل', 'تم': 'مكتمل',
  'تم التواصل': 'مكتمل', 'تم التواصيل': 'مكتمل', 'تو التواصل': 'مكتمل',
  'الغاء': 'ملغي', 'إلغاء': 'ملغي', 'العاء': 'ملغي',
  'تكرار ملغي': 'ملغي', 'تكرار': 'ملغي', 'تكراى': 'ملغي',
  'متكرر': 'ملغي', 'مكرر': 'ملغي',
  'الرقم غير صحيح': 'ملغي', 'الرقم غير موجود بالخدمه': 'ملغي',
  'رقم غلط': 'ملغي', 'غير موجود بالخدمه': 'ملغي', 'خارج الخدمه': 'ملغي',
  'مغلق ومعندوش واتساب': 'ملغي', 'مقفول ومعندوش واتساب': 'ملغي',
  'مطلبش حاجة': 'ملغي', 'مطلبش حاجه': 'ملغي', 'ردت وقفلت': 'ملغي',
  'لم يتم الرد': 'لم يرد', 'لم يرد': 'لم يرد', 'لا يوجد رد': 'لم يرد',
  'لم يتم الرد ولا يوجد واتساب': 'لم يرد', 'ام يتم الرد': 'لم يرد',
  'واتساب': 'واتساب', 'وانساب': 'واتساب', 'واتسال': 'واتساب',
  'هنبعت واتساب': 'واتساب', 'هرجع واتساب': 'واتساب',
  'قيد المراجعه': 'قيد المراجعة',
}
