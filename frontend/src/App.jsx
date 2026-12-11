import { useCallback, useEffect, useRef, useState } from 'react'
import './index.css'

// ============================================================
// HELPERS
// ============================================================
const API = import.meta.env.VITE_API_URL || 'http://localhost:8000'

const formatRp = (n) =>
  n == null ? '-' : 'Rp ' + Number(n).toLocaleString('id-ID')

const formatBytes = (bytes) => {
  if (bytes < 1024) return bytes + ' B'
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB'
  return (bytes / (1024 * 1024)).toFixed(2) + ' MB'
}

const formatTanggal = (value) => {
  if (!value) return 'Pilih tanggal'
  const [year, month, day] = value.split('-').map(Number)
  return new Intl.DateTimeFormat('id-ID', {
    day: 'numeric', month: 'long', year: 'numeric',
  }).format(new Date(year, month - 1, day))
}

const formatRpInput = (n) => {
  if (!n) return ''
  return Number(n).toLocaleString('id-ID')
}

// ============================================================
// TOAST SYSTEM
// ============================================================
let toastIdCounter = 0

function ToastContainer({ toasts, onRemove }) {
  return (
    <div className="toast-container">
      {toasts.map(t => (
        <Toast key={t.id} toast={t} onRemove={onRemove} />
      ))}
    </div>
  )
}

function Toast({ toast, onRemove }) {
  const [exiting, setExiting] = useState(false)

  const handleRemove = useCallback(() => {
    setExiting(true)
    setTimeout(() => onRemove(toast.id), 300)
  }, [toast.id, onRemove])

  useEffect(() => {
    const timer = setTimeout(handleRemove, toast.duration || 4500)
    return () => clearTimeout(timer)
  }, [handleRemove, toast.duration])

  const icons = { success: '✅', error: '❌', warning: '⚠️' }
  const titles = { success: 'Berhasil!', error: 'Terjadi Kesalahan', warning: 'Perhatian' }

  return (
    <div className={`toast toast-${toast.type} ${exiting ? 'toast-exit' : ''}`}>
      <div className="toast-icon">{icons[toast.type]}</div>
      <div className="toast-content">
        <div className="toast-title">{toast.title || titles[toast.type]}</div>
        {toast.message && <div className="toast-message">{toast.message}</div>}
      </div>
      <button className="toast-close" onClick={handleRemove} aria-label="Tutup notifikasi">×</button>
      <div
        className="toast-progress"
        style={{ animationDuration: `${toast.duration || 4500}ms` }}
      />
    </div>
  )
}

function useToast() {
  const [toasts, setToasts] = useState([])

  const addToast = useCallback((type, title, message, duration) => {
    const id = ++toastIdCounter
    setToasts(prev => [...prev, { id, type, title, message, duration }])
  }, [])

  const removeToast = useCallback((id) => {
    setToasts(prev => prev.filter(t => t.id !== id))
  }, [])

  return { toasts, addToast, removeToast }
}

// ============================================================
// CONFIRM MODAL
// ============================================================
function ConfirmModal({ outlet, tanggal, fileName, admStnk, admTnkb, onConfirm, onCancel, loading }) {
  return (
    <div className="modal-overlay" onClick={onCancel}>
      <div className="modal" onClick={e => e.stopPropagation()}>
        <div className="modal-icon">⚡</div>
        <div className="modal-title">Konfirmasi Injeksi Data</div>
        <div className="modal-body">
          Data berikut akan ditulis ke <strong>SISTEM PENDAPATAN TEMPLATE.xlsm</strong>. Pastikan file tersebut sudah <strong>ditutup</strong> di Microsoft Excel sebelum melanjutkan.

          <div className="modal-detail">
            <div className="modal-detail-row">
              <span>Outlet</span>
              <span>{outlet}</span>
            </div>
            <div className="modal-detail-row">
              <span>Tanggal STS</span>
              <span>{formatTanggal(tanggal)}</span>
            </div>
            <div className="modal-detail-row">
              <span>File PDF</span>
              <span style={{ maxWidth: 200, overflow: 'hidden', textOverflow: 'ellipsis' }}>{fileName}</span>
            </div>
            {admStnk > 0 && (
              <div className="modal-detail-row">
                <span>ADM STNK</span>
                <span>{formatRp(admStnk)}</span>
              </div>
            )}
            {admTnkb > 0 && (
              <div className="modal-detail-row">
                <span>ADM TNKB</span>
                <span>{formatRp(admTnkb)}</span>
              </div>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <button className="btn btn-outline" onClick={onCancel} disabled={loading}>
            Batal
          </button>
          <button className="btn btn-success" onClick={onConfirm} disabled={loading}>
            {loading
              ? <><span className="spinner" /> Menginjeksi...</>
              : <>⚡ Ya, Inject Sekarang</>}
          </button>
        </div>
      </div>
    </div>
  )
}

// ============================================================
// SUB-COMPONENTS
// ============================================================

function Step({ num, label, status }) {
  return (
    <div className={`step ${status}`}>
      <div className="step-dot">
        {status === 'done' ? '✓' : num}
      </div>
      <span className="step-label">{label}</span>
    </div>
  )
}

function StepLine({ done }) {
  return <div className={`step-line ${done ? 'done' : ''}`} />
}

function StatCard({ label, value, unit, variant }) {
  return (
    <div className="stat-card">
      <div className="stat-label">{label}</div>
      <div className={`stat-value ${variant || ''}`}>{value}</div>
      {unit && <div className="stat-unit">{unit}</div>}
    </div>
  )
}

function ProvTable({ data }) {
  if (!data || data.length === 0)
    return <p className="text-muted text-sm">Tidak ada data.</p>

  const totalBbnkbPokok = data.reduce((s, r) => s + (r['BBNKB Pokok'] || 0), 0)
  const totalBbnkbDenda = data.reduce((s, r) => s + (r['Total BBNKB Denda'] || 0), 0)
  const totalPkbPokok   = data.reduce((s, r) => s + (r['PKB Pokok'] || 0), 0)
  const totalPkbDenda   = data.reduce((s, r) => s + (r['Total PKB Denda'] || 0), 0)

  return (
    <div>
      <div className="table-wrapper">
        <table>
          <thead>
            <tr>
              <th style={{ width: 36, textAlign: 'center' }}>#</th>
              <th>Kode</th>
              <th>Nama di PDF</th>
              <th>Nama di Excel</th>
              <th style={{ textAlign: 'right' }}>BBNKB Pokok</th>
              <th style={{ textAlign: 'right' }}>Total BBNKB Denda</th>
              <th style={{ textAlign: 'right' }}>PKB Pokok</th>
              <th style={{ textAlign: 'right' }}>Total PKB Denda</th>
            </tr>
          </thead>
          <tbody>
            {data.map((row, i) => (
              <tr key={i}>
                <td className="td-row-num">{i + 1}</td>
                <td className="td-code">{row['Kode']}</td>
                <td>{row['Nama di PDF']}</td>
                <td>
                  {row['Nama di Excel']
                    ? <span className="badge badge-accent">{row['Nama di Excel']}</span>
                    : <span className="badge badge-warning">Belum ter-mapping</span>}
                </td>
                <td className="td-money">{formatRp(row['BBNKB Pokok'])}</td>
                <td className="td-money">{formatRp(row['Total BBNKB Denda'])}</td>
                <td className="td-money">{formatRp(row['PKB Pokok'])}</td>
                <td className="td-money">{formatRp(row['Total PKB Denda'])}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <div className="table-footer">
          <span>Total: <span className="table-footer-count">{data.length} baris</span></span>
          <span style={{ display: 'flex', gap: 20, fontSize: 12, flexWrap: 'wrap' }}>
            <span>BBNKB: <strong>{formatRp(totalBbnkbPokok)}</strong></span>
            <span>BBNKB Denda: <strong>{formatRp(totalBbnkbDenda)}</strong></span>
            <span>PKB: <strong>{formatRp(totalPkbPokok)}</strong></span>
            <span>PKB Denda: <strong>{formatRp(totalPkbDenda)}</strong></span>
          </span>
        </div>
      </div>
    </div>
  )
}

function OpsenTable({ data }) {
  if (!data || data.length === 0)
    return <p className="text-muted text-sm">Tidak ada data.</p>

  const totalBbnkb = data.reduce((s, r) => s + (r['Opsen BBNKB Pokok'] || 0), 0)
  const totalPkb   = data.reduce((s, r) => s + (r['Opsen PKB Pokok'] || 0), 0)

  return (
    <div>
      <div className="table-wrapper">
        <table>
          <thead>
            <tr>
              <th style={{ width: 36, textAlign: 'center' }}>#</th>
              <th>Kode Kab/Kota</th>
              <th>Nama di PDF</th>
              <th>Nama di Excel</th>
              <th style={{ textAlign: 'right' }}>Opsen BBNKB</th>
              <th style={{ textAlign: 'right' }}>Opsen PKB</th>
            </tr>
          </thead>
          <tbody>
            {data.map((row, i) => (
              <tr key={i}>
                <td className="td-row-num">{i + 1}</td>
                <td className="td-code">{row['Kode Kab/Kota']}</td>
                <td>{row['Nama di PDF']}</td>
                <td>
                  {row['Nama di Excel']
                    ? <span className="badge badge-accent">{row['Nama di Excel']}</span>
                    : <span className="badge badge-warning">Belum ter-mapping</span>}
                </td>
                <td className="td-money">{formatRp(row['Opsen BBNKB Pokok'])}</td>
                <td className="td-money">{formatRp(row['Opsen PKB Pokok'])}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <div className="table-footer">
          <span>Total: <span className="table-footer-count">{data.length} baris</span></span>
          <span style={{ display: 'flex', gap: 20, fontSize: 12 }}>
            <span>Opsen BBNKB: <strong>{formatRp(totalBbnkb)}</strong></span>
            <span>Opsen PKB: <strong>{formatRp(totalPkb)}</strong></span>
          </span>
        </div>
      </div>
    </div>
  )
}

// ============================================================
// MAIN APP
// ============================================================
export default function App() {
  const datePickerRef = useRef(null)
  const { toasts, addToast, removeToast } = useToast()

  const [theme,   setTheme]   = useState(() => localStorage.getItem('samsat-theme') || 'light')
  const [outlet,  setOutlet]  = useState('Induk Garut')
  const [tanggal, setTanggal] = useState(new Date().toISOString().slice(0, 10))
  const [file,    setFile]    = useState(null)
  const [admStnk, setAdmStnk] = useState(0)
  const [admTnkb, setAdmTnkb] = useState(0)
  const [isDragOver, setIsDragOver] = useState(false)

  const [preview,   setPreview]   = useState(null)
  const [injectRes, setInjectRes] = useState(null)

  const [phase,         setPhase]         = useState('input')
  const [loading,       setLoading]       = useState(false)
  const [error,         setError]         = useState(null)
  const [errorType,     setErrorType]     = useState('error')
  const [fileOpenError, setFileOpenError] = useState(null)
  const [openingFile,   setOpeningFile]   = useState(null)
  const [activeTab,     setActiveTab]     = useState('prov')
  const [showConfirm,   setShowConfirm]   = useState(false)

  useEffect(() => {
    document.documentElement.dataset.theme = theme
    localStorage.setItem('samsat-theme', theme)
  }, [theme])

  const OUTLETS = [
    'Induk Garut', 'Outlet Cikajang', 'Outlet Limbangan',
    'Outlet Pameungpeuk', 'Samades (Samdong 1)', 'Samdong 2',
    'Samkel 1', 'Samkel 2', 'Samkel 3', 'M-Kios (Kiosk Sakti)',
  ]

  // ---- Drag & Drop handlers ----
  const handleDragOver = (e) => { e.preventDefault(); setIsDragOver(true) }
  const handleDragLeave = () => setIsDragOver(false)
  const handleDrop = (e) => {
    e.preventDefault()
    setIsDragOver(false)
    const f = e.dataTransfer.files?.[0]
    if (f && f.name.toLowerCase().endsWith('.pdf')) {
      setFile(f); setPreview(null); setInjectRes(null); setError(null)
    } else if (f) {
      addToast('error', 'Format Tidak Didukung', 'Hanya file PDF yang dapat diproses.')
    }
  }

  const handleFileChange = (e) => {
    const f = e.target.files?.[0]
    if (f) { setFile(f); setPreview(null); setInjectRes(null); setError(null) }
  }

  const handleOpenDatePicker = () => {
    const picker = datePickerRef.current
    if (typeof picker?.showPicker === 'function') picker.showPicker()
    else picker?.click()
  }

  const handleOpenFile = async (target) => {
    setOpeningFile(target)
    setFileOpenError(null)

    const fd = new FormData()
    fd.append('target', target)
    if (target === 'backup') fd.append('backup_path', injectRes?.hasil?.backup_path || '')

    try {
      const res  = await fetch(`${API}/api/open-file`, { method: 'POST', body: fd })
      const data = await res.json()
      if (!res.ok) throw new Error(data.detail || 'File tidak dapat dibuka.')
      addToast('success', 'File Dibuka', `${target === 'backup' ? 'File backup' : 'File Excel master'} sedang dibuka.`)
    } catch (e) {
      setFileOpenError(e.message)
      addToast('error', 'Gagal Membuka File', e.message)
    } finally {
      setOpeningFile(null)
    }
  }

  const handlePreview = async () => {
    if (!file) {
      addToast('warning', 'File Belum Dipilih', 'Pilih file PDF STS terlebih dahulu.')
      setError('Pilih file PDF terlebih dahulu.')
      setErrorType('error')
      return
    }
    setLoading(true); setError(null); setPreview(null)
    setErrorType('error')

    const fd = new FormData()
    fd.append('file', file)
    fd.append('outlet', outlet)

    try {
      const res  = await fetch(`${API}/api/preview`, { method: 'POST', body: fd })
      const data = await res.json()
      if (!res.ok) throw new Error(data.detail || 'Gagal mem-parsing PDF.')
      setPreview(data)
      setPhase('preview')
      addToast('success', 'Parsing Berhasil!', `${data.ringkasan?.jumlah_prov || 0} baris PROV dan ${data.ringkasan?.jumlah_opsen || 0} baris OPSEN ditemukan.`)
    } catch (e) {
      setError(e.message)
      setErrorType('error')
      addToast('error', 'Gagal Parsing PDF', e.message)
    } finally {
      setLoading(false)
    }
  }

  const doInject = async () => {
    if (!file) { setError('File PDF tidak tersedia.'); setErrorType('error'); return }
    setLoading(true); setError(null)
    setErrorType('error')

    const fd = new FormData()
    fd.append('file', file)
    fd.append('outlet', outlet)
    fd.append('tanggal', tanggal)
    fd.append('adm_stnk', admStnk)
    fd.append('adm_tnkb', admTnkb)

    try {
      const res  = await fetch(`${API}/api/inject`, { method: 'POST', body: fd })
      const data = await res.json()
      if (!res.ok) {
        if (res.status === 409) setErrorType('warning')
        throw new Error(data.detail || 'Gagal inject ke Excel.')
      }
      setInjectRes(data)
      setPhase('result')
      addToast(
        'success',
        'Inject Berhasil!',
        `${data.hasil?.injected_prov || 0} wilayah PROV dan ${data.hasil?.injected_opsen || 0} Kab/Kota OPSEN berhasil dicatat.`,
        6000
      )
    } catch (e) {
      setError(e.message)
      addToast(e.message.includes('dibuka') ? 'warning' : 'error', 'Inject Gagal', e.message, 6000)
    } finally {
      setLoading(false)
      setShowConfirm(false)
    }
  }

  const handleInjectClick = () => setShowConfirm(true)
  const handleConfirmCancel = () => { if (!loading) setShowConfirm(false) }

  const handleReset = () => {
    setFile(null); setPreview(null); setInjectRes(null)
    setError(null); setErrorType('error'); setFileOpenError(null)
    setPhase('input'); setActiveTab('prov'); setShowConfirm(false)
  }

  // ---- Derived ----
  const stepStatus = (n) => {
    if (phase === 'input')   return n === 1 ? 'active' : 'idle'
    if (phase === 'preview') return n <= 1 ? 'done' : n === 2 ? 'active' : 'idle'
    return 'done'
  }

  const r = preview?.ringkasan

  // ============================================================
  // RENDER
  // ============================================================
  return (
    <div className="app-wrapper">
      <div className="container">

        {/* ---- TOAST CONTAINER ---- */}
        <ToastContainer toasts={toasts} onRemove={removeToast} />

        {/* ---- CONFIRM MODAL ---- */}
        {showConfirm && (
          <ConfirmModal
            outlet={outlet}
            tanggal={tanggal}
            fileName={file?.name}
            admStnk={admStnk}
            admTnkb={admTnkb}
            onConfirm={doInject}
            onCancel={handleConfirmCancel}
            loading={loading}
          />
        )}

        {/* ---- HERO ---- */}
        <div className="hero">
          <div className="hero-topline">
            <div className="brand-lockup">
              <div className="brand-mark" aria-hidden="true">BG</div>
              <div className="brand-copy">
                <div className="brand-agency">BAPENDA KABUPATEN GARUT</div>
                <div className="brand-service">SAMSAT GARUT · PENGELOLAAN DATA STS</div>
              </div>
            </div>
            <div className="hero-actions">
              <div className="hero-badge">SISTEM OTOMASI PELAPORAN</div>
              <button
                className="theme-toggle"
                type="button"
                onClick={() => setTheme(c => c === 'light' ? 'dark' : 'light')}
                aria-label={theme === 'light' ? 'Aktifkan tema gelap' : 'Aktifkan tema terang'}
                aria-pressed={theme === 'dark'}
              >
                <span aria-hidden="true">{theme === 'light' ? '☾' : '☀'}</span>
                {theme === 'light' ? 'Mode Gelap' : 'Mode Terang'}
              </button>
            </div>
          </div>
          <h1>Injeksi Data STS ke Excel</h1>
          <p>Unggah laporan STS Online, periksa hasil parsing, lalu catat data ke workbook pendapatan.</p>
        </div>

        {/* ---- PROGRESS STEPS ---- */}
        <div className="card" style={{ padding: '20px 28px' }}>
          <div className="steps">
            <Step num={1} label="Input & Upload" status={stepStatus(1)} />
            <StepLine done={phase !== 'input'} />
            <Step num={2} label="Preview Data" status={stepStatus(2)} />
            <StepLine done={phase === 'result'} />
            <Step num={3} label="Inject Excel" status={stepStatus(3)} />
          </div>
        </div>

        {/* ============================================================
            PHASE 1: INPUT
            ============================================================ */}
        {phase === 'input' && (
          <div className="workspace-layout animate-in">
            <aside className="workspace-sidebar">

              {/* Config */}
              <div className="card">
                <div className="card-title">Konfigurasi</div>
                <div className="form-grid">
                  <div className="field">
                    <label>Outlet / Sumber STS</label>
                    <select value={outlet} onChange={e => setOutlet(e.target.value)}>
                      {OUTLETS.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                  <div className="field">
                    <label>Tanggal STS</label>
                    <div className="date-picker-control">
                      <button type="button" className="date-picker-button" onClick={handleOpenDatePicker}>
                        <span>{formatTanggal(tanggal)}</span>
                        <span className="date-picker-icon" aria-hidden="true">▦</span>
                      </button>
                      <input
                        ref={datePickerRef}
                        className="date-picker-native"
                        type="date"
                        aria-label="Pilih tanggal STS"
                        value={tanggal}
                        onChange={e => setTanggal(e.target.value)}
                      />
                    </div>
                  </div>
                </div>

                <div className="divider" />

                <div className="field">
                  <label>Input Manual (opsional)</label>
                  <div className="form-grid">
                    <div className="field">
                      <label style={{ fontSize: '12px' }}>ADM STNK</label>
                      <div className="input-rp-wrapper">
                        <span className="input-rp-prefix">Rp</span>
                        <input
                          type="number" min="0" step="1000" value={admStnk}
                          onChange={e => setAdmStnk(Number(e.target.value))}
                          placeholder="0"
                        />
                      </div>
                    </div>
                    <div className="field">
                      <label style={{ fontSize: '12px' }}>ADM TNKB</label>
                      <div className="input-rp-wrapper">
                        <span className="input-rp-prefix">Rp</span>
                        <input
                          type="number" min="0" step="1000" value={admTnkb}
                          onChange={e => setAdmTnkb(Number(e.target.value))}
                          placeholder="0"
                        />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              {/* Upload */}
              <div className="card">
                <div className="card-title">Upload PDF STS Online</div>
                {file ? (
                  <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10 }}>
                    <div className="file-selected" style={{ flex: 1 }}>
                      <span className="file-icon">📄</span>
                      <div className="file-info">
                        <div className="file-name">{file.name}</div>
                        <div className="file-size">{formatBytes(file.size)}</div>
                      </div>
                      <span className="badge badge-success">Siap</span>
                    </div>
                    <button
                      className="btn btn-outline"
                      style={{ padding: '10px 14px', flexShrink: 0 }}
                      onClick={() => { setFile(null); setError(null) }}
                    >
                      Ganti
                    </button>
                  </div>
                ) : (
                  <div
                    className={`file-upload-area ${isDragOver ? 'drag-over' : ''}`}
                    onDragOver={handleDragOver}
                    onDragLeave={handleDragLeave}
                    onDrop={handleDrop}
                  >
                    <input type="file" accept=".pdf" onChange={handleFileChange} />
                    <span className="file-upload-icon">📁</span>
                    <div className="file-upload-text">
                      <strong>Klik untuk pilih file</strong> atau drag & drop
                      <span className="file-upload-hint">
                        Format: PDF · Laporan STS Online SAMSAT
                      </span>
                    </div>
                  </div>
                )}
              </div>

              {error && (
                <div className="alert alert-error mb-16 animate-in">
                  <span className="alert-icon">⚠️</span>
                  <span>{error}</span>
                </div>
              )}

              <div
                data-tooltip={!file ? 'Upload file PDF terlebih dahulu' : undefined}
                style={{ display: 'block' }}
              >
                <button
                  className="btn btn-primary"
                  onClick={handlePreview}
                  disabled={loading || !file}
                  style={{ width: '100%', marginBottom: 20 }}
                >
                  {loading
                    ? <><span className="spinner" /> Mem-parsing PDF...</>
                    : <>🔍 Parsing &amp; Preview Data</>}
                </button>
              </div>
            </aside>

            <main className="workspace-content">
              <section className="card workspace-welcome">
                <div className="card-title">Alur Pengolahan STS</div>
                <h2>Siapkan dan periksa data sebelum dicatat</h2>
                <p>Lengkapi outlet dan tanggal di panel kiri, unggah PDF STS, lalu jalankan parsing untuk melihat rincian data.</p>
                <div className="welcome-checklist">
                  <div>
                    <span>01</span>
                    <div>
                      <strong>Pilih sumber</strong>
                      <small>Tentukan outlet dan tanggal sesuai STS.</small>
                    </div>
                  </div>
                  <div>
                    <span>02</span>
                    <div>
                      <strong>Unggah dokumen</strong>
                      <small>Gunakan PDF STS Online yang akan diproses. Drag & drop didukung.</small>
                    </div>
                  </div>
                  <div>
                    <span>03</span>
                    <div>
                      <strong>Periksa hasil</strong>
                      <small>Pastikan wilayah dan nominal benar sebelum injeksi.</small>
                    </div>
                  </div>
                </div>
                <div className="welcome-note">
                  Data baru akan ditulis ke Excel setelah Anda memeriksa preview dan mengkonfirmasi di dialog injeksi.
                </div>
              </section>
            </main>
          </div>
        )}

        {/* ============================================================
            PHASE 2: PREVIEW
            ============================================================ */}
        {phase === 'preview' && preview && (
          <div className="workspace-layout workspace-layout-preview animate-in">
            <aside className="workspace-sidebar">
              <div className="card preview-context">
                <div className="card-title">Dokumen Terpilih</div>
                <div className="context-item"><span>Outlet</span><strong>{outlet}</strong></div>
                <div className="context-item"><span>Tanggal STS</span><strong>{formatTanggal(tanggal)}</strong></div>
                <div className="context-item context-file"><span>File PDF</span><strong title={file?.name}>{file?.name || '-'}</strong></div>
                <div className="divider" />
                <div className="context-item"><span>ADM STNK</span><strong>{formatRp(admStnk)}</strong></div>
                <div className="context-item"><span>ADM TNKB</span><strong>{formatRp(admTnkb)}</strong></div>
                <button className="btn btn-outline context-back" onClick={handleReset} disabled={loading}>
                  ← Ubah Input
                </button>
              </div>
            </aside>

            <main className="workspace-content">
              <div className="card">
                <div className="card-title">Ringkasan Data Hasil Parsing</div>
                <div className="preview-source">
                  <span>Outlet: <strong>{outlet}</strong></span>
                  <span className="preview-source-separator">•</span>
                  <span>File: <strong>{file?.name || '-'}</strong></span>
                </div>
                <div className="stats-grid">
                  <StatCard label="Wilayah PROV"      value={r.jumlah_prov}                  unit="baris ditemukan" variant="accent" />
                  <StatCard label="Kab/Kota OPSEN"    value={r.jumlah_opsen}                 unit="baris ditemukan" variant="accent" />
                  <StatCard label="Total BBNKB Pokok" value={formatRp(r.total_bbnkb_pokok)}  unit="PKB2 PROV" />
                  <StatCard label="Total BBNKB Denda" value={formatRp(r.total_bbnkb_denda)}  unit="PKB2 PROV" />
                  <StatCard label="Total PKB Pokok"   value={formatRp(r.total_pkb_pokok)}    unit="PKB2 PROV" />
                  <StatCard label="Total Opsen PKB"   value={formatRp(r.total_opsen_pkb)}    unit="PKB2 OPSEN" />
                  <StatCard label="SWDKLLJ Total"     value={formatRp(preview.swdkllj.total)} unit="Jasa Raharja" />
                  <StatCard label="Opsen BBNKB"       value={formatRp(r.total_opsen_bbnkb)}  unit="PKB2 OPSEN" />
                </div>

                {/* Tabs */}
                <div className="tabs">
                  <button className={`tab ${activeTab === 'prov'  ? 'active' : ''}`} onClick={() => setActiveTab('prov')}>
                    PKB2 PROV ({preview.prov.length})
                  </button>
                  <button className={`tab ${activeTab === 'opsen' ? 'active' : ''}`} onClick={() => setActiveTab('opsen')}>
                    PKB2 OPSEN ({preview.opsen.length})
                  </button>
                  <button className={`tab ${activeTab === 'jr'    ? 'active' : ''}`} onClick={() => setActiveTab('jr')}>
                    SWDKLLJ
                  </button>
                </div>

                {activeTab === 'prov'  && <ProvTable  data={preview.prov}  />}
                {activeTab === 'opsen' && <OpsenTable data={preview.opsen} />}
                {activeTab === 'jr'    && (
                  <div className="stats-grid">
                    <StatCard label="SWDKLLJ Pokok" value={formatRp(preview.swdkllj.pokok)} />
                    <StatCard label="SWDKLLJ Denda" value={formatRp(preview.swdkllj.denda)} />
                    <StatCard label="SWDKLLJ Total" value={formatRp(preview.swdkllj.total)} variant="success" />
                  </div>
                )}
              </div>

              <div className="alert alert-warning mt-16 mb-16">
                <span className="alert-icon">⚠️</span>
                <span>
                  <strong>Sebelum inject:</strong> Pastikan file{' '}
                  <code className="warning-file-name">
                    SISTEM PENDAPATAN TEMPLATE.xlsm
                  </code>{' '}
                  sudah <strong>ditutup</strong> di Microsoft Excel.
                </span>
              </div>

              {error && (
                <div className={`alert alert-${errorType} mb-16 animate-in`} role="alert">
                  <span className="alert-icon">⚠️</span>
                  <span>
                    {errorType === 'warning' && <strong>Perhatian: </strong>}
                    {error}
                  </span>
                </div>
              )}

              <div style={{ display: 'flex', gap: 12 }}>
                <button className="btn btn-success" onClick={handleInjectClick} disabled={loading}>
                  {loading
                    ? <><span className="spinner" /> Menginjeksi ke Excel...</>
                    : <>⚡ Inject ke Excel Master</>}
                </button>
              </div>
            </main>
          </div>
        )}

        {/* ============================================================
            PHASE 3: RESULT
            ============================================================ */}
        {phase === 'result' && injectRes && (
          <div className="workspace-layout workspace-layout-preview animate-in-scale">
            <aside className="workspace-sidebar">
              <div className="card preview-context">
                <div className="card-title">Proses Selesai</div>
                <div className="context-item"><span>Outlet</span><strong>{outlet}</strong></div>
                <div className="context-item"><span>Tanggal STS</span><strong>{formatTanggal(tanggal)}</strong></div>
                <div className="context-item context-file"><span>File PDF</span><strong title={file?.name}>{file?.name || '-'}</strong></div>
              </div>
            </aside>

            <main className="workspace-content">
              <div className="card">
                <div className="result-header">
                  <div className="result-icon">✅</div>
                  <div>
                    <div className="result-title">Inject Berhasil!</div>
                    <div className="result-subtitle">Data telah disimpan ke Excel Master.</div>
                  </div>
                </div>

                <div className="stats-grid">
                  <StatCard
                    label="PKB2 PROV"
                    value={injectRes.hasil.injected_prov}
                    unit="wilayah diinjeksi"
                    variant="success"
                  />
                  <StatCard
                    label="PKB2 OPSEN"
                    value={injectRes.hasil.injected_opsen}
                    unit="kab/kota diinjeksi"
                    variant="success"
                  />
                  <StatCard
                    label="REKAP HARIAN"
                    value={injectRes.hasil.rekap_done ? '✓ Berhasil' : '✗ Tidak ditemukan'}
                    variant={injectRes.hasil.rekap_done ? 'success' : ''}
                  />
                </div>

                {injectRes.hasil.skipped_prov?.length > 0 && (
                  <div className="alert alert-warning mt-16">
                    <span className="alert-icon">⚠️</span>
                    <div>
                      <strong>PKB2 PROV — tidak cocok:</strong><br />
                      <span style={{ fontSize: '12px', marginTop: 4, display: 'block' }}>
                        {injectRes.hasil.skipped_prov.join(', ')}
                      </span>
                    </div>
                  </div>
                )}

                {injectRes.hasil.skipped_opsen?.length > 0 && (
                  <div className="alert alert-warning mt-16">
                    <span className="alert-icon">⚠️</span>
                    <div>
                      <strong>PKB2 OPSEN — tidak cocok:</strong><br />
                      <span style={{ fontSize: '12px', marginTop: 4, display: 'block' }}>
                        {injectRes.hasil.skipped_opsen.join(', ')}
                      </span>
                    </div>
                  </div>
                )}

                <div className="alert alert-info mt-16">
                  <span className="alert-icon">🗂️</span>
                  <div>
                    <strong>Backup otomatis tersimpan di:</strong><br />
                    <code className="font-mono" style={{ marginTop: 4, display: 'block', wordBreak: 'break-all' }}>
                      {injectRes.hasil.backup_path}
                    </code>
                  </div>
                </div>

                <div className="result-file-actions">
                  <button className="btn btn-outline" onClick={() => handleOpenFile('backup')} disabled={Boolean(openingFile)}>
                    {openingFile === 'backup' ? <><span className="spinner spinner-dark" /> Membuka backup...</> : <>🗂️ Buka File Backup</>}
                  </button>
                  <button className="btn btn-primary" onClick={() => handleOpenFile('workbook')} disabled={Boolean(openingFile)}>
                    {openingFile === 'workbook' ? <><span className="spinner" /> Membuka Excel...</> : <>📊 Buka File Excel</>}
                  </button>
                </div>

                {fileOpenError && (
                  <div className="alert alert-error mt-16" role="alert">
                    <span className="alert-icon">⚠️</span>
                    <span>{fileOpenError}</span>
                  </div>
                )}
              </div>

              <button className="btn btn-primary mt-20" onClick={handleReset} style={{ width: '100%' }}>
                🔄 Proses File Baru
              </button>
            </main>
          </div>
        )}

      </div>
    </div>
  )
}
