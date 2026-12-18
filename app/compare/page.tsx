'use client'

import { Fragment, useEffect, useRef, useState } from 'react'
import Link from 'next/link'
import * as XLSX from 'xlsx'
import { Workbook as ExcelJSWorkbook, type Buffer as ExcelJSBuffer } from 'exceljs'
import { supabase } from '@/lib/supabase'
import { parsePO } from '@/lib/po-parser'
import { isUnlocked } from '@/lib/auth'
import LockButton from '@/components/LockButton'
import PasswordModal from '@/components/PasswordModal'
import NavBar from '@/components/NavBar'

interface POItemDB {
  id: string
  project: string
  supplier: string
  item_code: string
  description: string | null
  fob_price: number
  currency: string
  document_no: string | null
  document_date: string | null
  file_name: string | null
  uploaded_at: string
}

// po_items row used by the Price History export, after optional currency
// conversion — wasConverted flags a cell whose price was computed via the
// user's exchange rate rather than quoted directly in that currency.
interface HistoryRow extends POItemDB {
  wasConverted: boolean
}

interface Settings {
  cny_rate: number
  usd_rate: number
  ddp_multiplier: number
}

interface LatestPrice {
  fob_price: number
  currency: string
  uploaded_at: string
}

interface TableRow {
  item_code: string
  description: string
  prices: Record<string, LatestPrice>
}

const THAI_COST = 'ทุนไทย'

// Excel ROUNDUP-style: always rounds away from zero, never down — e.g. 12.341
// becomes 12.35, not 12.34 — so every price/derived value in this page
// actually HAS only 2 decimal places (not just displayed with 2). A tiny
// epsilon compensates for binary floating-point noise (e.g. 12.30 * 100 can
// come out as 1229.999999999998) so an already-exact value isn't bumped up.
function roundUp2(value: number): number {
  if (value == null || !isFinite(value)) return value
  const sign = value < 0 ? -1 : 1
  // "+ 0" normalizes a -0 result (e.g. from an input of exactly 0) back to
  // +0, so it displays as "0.00" instead of a confusing "-0.00".
  return (sign * Math.ceil(Math.abs(value) * 100 - 1e-9) / 100) + 0
}

// Same rule applied to a ratio (0.1234) backing an "X.XX%" cell, so once
// expressed as a percentage it also only has 2 real decimal places.
function roundUpPercent(ratio: number): number {
  return roundUp2(ratio * 100) / 100
}

// True when a raw parsed value carries more than 2 decimal places (beyond
// floating-point noise) — used to warn before an upload silently rounds it.
function hasExtraDecimals(value: number): boolean {
  return Math.abs(Math.round(value * 100) - value * 100) > 1e-6
}

// po_items can run well past PostgREST's default 1000-row cap on a single
// select (2800+ rows and growing) — any unranged select on it silently
// drops rows past the cap, which is how a newly-uploaded project ("Vietnam")
// went missing from the project list, and how the 7-11 project's Cost
// Compare table was quietly missing items that hadn't been re-quoted
// recently. Every po_items fetch must page through with .range() instead.
// orderCol must be a column with distinct, stable values (e.g. "id") so
// page boundaries never repeat or skip a row.
async function fetchAllRows<T>(
  pageFn: (from: number, to: number) => PromiseLike<{ data: T[] | null; error: unknown }>
): Promise<T[]> {
  const pageSize = 1000
  const all: T[] = []
  for (let from = 0; ; from += pageSize) {
    const { data, error } = await pageFn(from, from + pageSize - 1)
    if (error || !data) break
    all.push(...data)
    if (data.length < pageSize) break
  }
  return all
}

export default function ComparePage() {
  const [settings, setSettings] = useState<Settings>({ cny_rate: 4.85, usd_rate: 33.00, ddp_multiplier: 1.11 })
  const [editSettings, setEditSettings] = useState(false)
  const [settingsInput, setSettingsInput] = useState({ cny_rate: '', usd_rate: '', ddp_multiplier: '' })
  const [savingSettings, setSavingSettings] = useState(false)

  const [projects, setProjects] = useState<string[]>([])
  const [allSuppliers, setAllSuppliers] = useState<string[]>([])
  const [selectedProject, setSelectedProject] = useState('')
  const [suppliers, setSuppliers] = useState<string[]>([])
  const [supplierDates, setSupplierDates] = useState<Record<string, string>>({})
  const [tableRows, setTableRows] = useState<TableRow[]>([])
  const [loadingTable, setLoadingTable] = useState(false)

  const [exportProjects, setExportProjects] = useState<Set<string>>(new Set())
  const [exportingMulti, setExportingMulti] = useState(false)
  const [exportingHistory, setExportingHistory] = useState(false)
  const [historyCurrency, setHistoryCurrency] = useState<'separate' | 'USD' | 'CNY'>('separate')
  const [historyRate, setHistoryRate] = useState('')
  const [sortByDdp, setSortByDdp] = useState(false)
  const [excludedSuppliers, setExcludedSuppliers] = useState<Set<string>>(new Set())
  const [sortItemsBySaving, setSortItemsBySaving] = useState<'none' | 'desc' | 'asc'>('none')

  const [uploadProject, setUploadProject] = useState('')
  const [uploadSupplier, setUploadSupplier] = useState('')
  const [projectOpen, setProjectOpen] = useState(false)
  const [supplierOpen, setSupplierOpen] = useState(false)
  const [uploading, setUploading] = useState(false)
  const fileRef = useRef<HTMLInputElement>(null)

  const [history, setHistory] = useState<{ item_code: string; supplier: string; entries: POItemDB[] } | null>(null)
  const [replaceMode, setReplaceMode] = useState(false)
  const [search, setSearch] = useState('')
  const [showUploadGuide, setShowUploadGuide] = useState(false)

  interface UploadBatch { uploaded_at: string; file_name: string | null; count: number }
  const [managingSupplier, setManagingSupplier] = useState<string | null>(null)

  const [batches, setBatches] = useState<UploadBatch[]>([])
  const [loadingBatches, setLoadingBatches] = useState(false)
  const [deletingBatch, setDeletingBatch] = useState<string | null>(null)

  const [, setUnlocked] = useState(false)
  const [showPasswordModal, setShowPasswordModal] = useState(false)
  const [pendingAction, setPendingAction] = useState<(() => void) | null>(null)

  useEffect(() => { loadSettings(); loadProjects() }, [])

  function requireUnlock(action: () => void) {
    if (isUnlocked()) action()
    else { setPendingAction(() => action); setShowPasswordModal(true) }
  }

  async function loadSettings() {
    const { data } = await supabase.from('cost_settings').select('key, value')
    if (data) {
      const m = Object.fromEntries((data as { key: string; value: string }[]).map(r => [r.key, r.value]))
      setSettings({
        cny_rate: parseFloat(m.cny_rate ?? '4.85'),
        usd_rate: parseFloat(m.usd_rate ?? '33.00'),
        ddp_multiplier: parseFloat(m.ddp_multiplier ?? '1.11'),
      })
    }
  }

  async function saveSettings() {
    setSavingSettings(true)
    const updates = [
      { key: 'cny_rate', value: settingsInput.cny_rate || String(settings.cny_rate) },
      { key: 'usd_rate', value: settingsInput.usd_rate || String(settings.usd_rate) },
      { key: 'ddp_multiplier', value: settingsInput.ddp_multiplier || String(settings.ddp_multiplier) },
    ]
    for (const u of updates) await supabase.from('cost_settings').upsert(u)
    await loadSettings()
    setEditSettings(false)
    setSavingSettings(false)
  }

  async function loadProjects() {
    const rows = await fetchAllRows<{ project: string; supplier: string }>((from, to) =>
      supabase.from('po_items').select('project, supplier').order('id', { ascending: true }).range(from, to)
    )
    setProjects([...new Set(rows.map(r => r.project))].sort())
    setAllSuppliers([...new Set(rows.map(r => r.supplier))].sort())
  }

  // Pure fetch+build, no state writes — shared by the single-project view and
  // the multi-project export (which needs each project's own supplier set).
  async function fetchProjectTable(project: string): Promise<{ suppliers: string[]; supplierDates: Record<string, string>; rows: TableRow[] }> {
    const data = await fetchAllRows<POItemDB>((from, to) =>
      supabase.from('po_items').select('*').eq('project', project)
        .order('uploaded_at', { ascending: false }).order('id', { ascending: true })
        .range(from, to)
    )
    if (data.length === 0) return { suppliers: [], supplierDates: {}, rows: [] }

    const seen = new Set<string>()
    const latest: POItemDB[] = []
    for (const item of data) {
      const key = `${item.supplier}__${item.item_code}`
      if (!seen.has(key)) { seen.add(key); latest.push(item) }
    }
    // Pick description: prefer non-ทุนไทย suppliers (system data), fallback to ทุนไทย file
    const descMap = new Map<string, string>()
    const descDate = new Map<string, string>()
    for (const item of latest) {
      if (item.supplier === THAI_COST || !item.description) continue
      const cur = descDate.get(item.item_code)
      if (!cur || item.uploaded_at > cur) {
        descMap.set(item.item_code, item.description)
        descDate.set(item.item_code, item.uploaded_at)
      }
    }
    // Fill missing descriptions from ทุนไทย file
    for (const item of latest) {
      if (item.supplier !== THAI_COST || !item.description) continue
      if (!descMap.has(item.item_code)) descMap.set(item.item_code, item.description)
    }

    const supplierSet = new Set<string>()
    const itemMap = new Map<string, TableRow>()
    const dates: Record<string, string> = {}
    for (const item of latest) {
      supplierSet.add(item.supplier)
      if (!itemMap.has(item.item_code)) {
        itemMap.set(item.item_code, {
          item_code: item.item_code,
          description: descMap.get(item.item_code) ?? '',
          prices: {},
        })
      }
      itemMap.get(item.item_code)!.prices[item.supplier] = {
        // Defensively rounded on read too, so rows stored before this fix
        // (or ever written with extra precision) still display/export as
        // exactly 2 decimals without needing a data migration.
        fob_price: roundUp2(item.fob_price), currency: item.currency, uploaded_at: item.uploaded_at,
      }
      if (!dates[item.supplier] || item.uploaded_at > dates[item.supplier]) dates[item.supplier] = item.uploaded_at
    }
    return {
      suppliers: [...supplierSet].sort(),
      supplierDates: dates,
      rows: [...itemMap.values()].sort((a, b) => a.item_code.localeCompare(b.item_code)),
    }
  }

  async function loadProject(project: string) {
    setSelectedProject(project)
    setLoadingTable(true)
    const result = await fetchProjectTable(project)
    setSuppliers(result.suppliers)
    setSupplierDates(result.supplierDates)
    setTableRows(result.rows)
    setLoadingTable(false)
  }

  async function openManageModal(supplier: string) {
    setManagingSupplier(supplier)
    setLoadingBatches(true)
    const { data } = await supabase
      .from('po_items').select('uploaded_at, file_name')
      .eq('project', selectedProject).eq('supplier', supplier)
      .order('uploaded_at', { ascending: false })
    if (data) {
      const batchMap = new Map<string, UploadBatch>()
      for (const row of data as { uploaded_at: string; file_name: string | null }[]) {
        if (!batchMap.has(row.uploaded_at)) {
          batchMap.set(row.uploaded_at, { uploaded_at: row.uploaded_at, file_name: row.file_name, count: 0 })
        }
        batchMap.get(row.uploaded_at)!.count++
      }
      setBatches([...batchMap.values()])
    }
    setLoadingBatches(false)
  }

  async function deleteBatch(supplier: string, uploaded_at: string) {
    setDeletingBatch(uploaded_at)
    const { error } = await supabase.from('po_items').delete()
      .eq('project', selectedProject).eq('supplier', supplier).eq('uploaded_at', uploaded_at)
    if (error) { alert('ลบไม่สำเร็จ: ' + error.message) }
    else {
      await openManageModal(supplier)
      await loadProject(selectedProject)
      await loadProjects()
    }
    setDeletingBatch(null)
  }

  function parseThaiCostFile(buf: ArrayBuffer): { item_code: string; fob_price: number; description: string }[] {
    const wb = XLSX.read(buf, { type: 'array' })
    const visibleName = wb.SheetNames.find((name, i) => !wb.Workbook?.Sheets?.[i]?.Hidden) ?? wb.SheetNames[0]
    const ws = wb.Sheets[visibleName]
    const raw = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' })
    let headerIdx = -1, itemCol = -1, priceCol = -1, descCol = -1

    // Phase 1: find header row by searching for any cell containing "item" then "code"
    // Use [\s\S]* to match across any characters including newlines/spaces/merged text
    for (let i = 0; i < Math.min(raw.length, 20) && headerIdx < 0; i++) {
      const row = raw[i] as unknown[]
      for (let c = 0; c < row.length; c++) {
        if (/item[\s\S]*code/i.test(String(row[c]))) {
          headerIdx = i; itemCol = c
          for (let j = 0; j < row.length; j++) {
            // Collapse all whitespace so "UNIT PRICE" === "UNITPRICE"
            const h = String(row[j] || '').replace(/\s+/g, '').toLowerCase()
            if (priceCol < 0 && (h.includes('price') || h.includes('ราคา'))) priceCol = j
            if (descCol < 0 && (h.includes('desc') || h.includes('name') || h.includes('ชื่อ') || h.includes('สินค้า') || h.includes('product') || h.includes('รายการ') || h.includes('remark'))) descCol = j
          }
          break
        }
      }
    }

    // Phase 2: fallback — detect header row by looking for PO-code pattern in data
    if (headerIdx < 0) {
      for (let i = 0; i < Math.min(raw.length, 15) && headerIdx < 0; i++) {
        const row = raw[i] as unknown[]
        for (let c = 0; c < Math.min(row.length, 6); c++) {
          const cell = String(row[c] || '').trim()
          // Item codes typically start with a letter+digits like P29S..., P01S..., etc.
          if (/^[A-Z]\d{2}[A-Z0-9]{3,}/i.test(cell)) {
            headerIdx = i         // treat this data row as start (no header found)
            itemCol = c
            for (let j = 0; j < row.length; j++) {
              if (j === itemCol) continue
              const v = (raw[i] as unknown[])[j]
              if (typeof v === 'number' && v > 0) { priceCol = j; break }
            }
            break
          }
        }
      }
      // If fallback detected, subtract 1 so loop starts at headerIdx+1 = first data row
      if (headerIdx >= 0) { /* headerIdx IS the first data row, handled below */ }
    }

    if (itemCol < 0) throw new Error('ไม่พบคอลัมน์ Item Code — ตรวจสอบว่าไฟล์มีหัวตาราง "ItemCode" หรือ "Item Code"')

    // Phase 3: still no price col? scan header row then first data row
    if (priceCol < 0) {
      const hrow = raw[headerIdx] as unknown[]
      for (let j = 0; j < hrow.length && priceCol < 0; j++) {
        if (j === itemCol || j === descCol) continue
        const h = String(hrow[j] || '').replace(/\s+/g, '').toLowerCase()
        if (h.includes('price') || h.includes('ราคา') || h.includes('unit')) priceCol = j
      }
      // fallback: look at first data row for a positive number column
      const dataRow = raw[headerIdx + 1] as unknown[] | undefined
      if (priceCol < 0 && dataRow) {
        for (let j = 0; j < dataRow.length && priceCol < 0; j++) {
          if (j === itemCol || j === descCol) continue
          const v = dataRow[j]
          if (typeof v === 'number' && v > 0) priceCol = j
        }
      }
    }

    if (priceCol < 0) throw new Error('ไม่พบคอลัมน์ราคา — ตรวจสอบว่าไฟล์มีคอลัมน์ "UNITPRICE" หรือ "Price"')

    // Fallback: if still no desc column, use column C (index 2) if it's not item/price
    if (descCol < 0 && itemCol !== 2 && priceCol !== 2) descCol = 2

    // Phase 4: read data (deduplicate by item_code — keep first occurrence)
    const dataStart = headerIdx + 1
    const seenCodes = new Set<string>()
    const items: { item_code: string; fob_price: number; description: string }[] = []
    for (let i = dataStart; i < raw.length; i++) {
      const row = raw[i] as unknown[]
      const item_code = String(row[itemCol] || '').trim()
      if (!item_code || /^(total|รวม)/i.test(item_code)) continue
      if (seenCodes.has(item_code)) continue
      const rawPrice = row[priceCol]
      const fob_price = typeof rawPrice === 'number' ? rawPrice : Number(String(rawPrice || '').replace(/,/g, '')) || 0
      const description = descCol >= 0 ? String(row[descCol] || '').trim() : ''
      if (item_code && fob_price > 0) { seenCodes.add(item_code); items.push({ item_code, fob_price, description }) }
    }
    return items
  }

  async function handleFileUpload(file: File) {
    setUploading(true)
    const proj = uploadProject.trim()
    const supp = uploadSupplier.trim()
    try {
      const buf = await file.arrayBuffer()
      let parsedItems: Array<{ item_code: string; fob_price: number; currency: string; description: string; document_no?: string | null; document_date?: string | null }>
      if (supp === THAI_COST) {
        // ทุนไทย: always use simple parser (price is already in THB, no FOB/DDP structure)
        const thaiItems = parseThaiCostFile(buf)
        parsedItems = thaiItems.map(i => ({ ...i, currency: 'THB', document_no: null, document_date: null }))
      } else {
        parsedItems = parsePO(buf).items
      }
      if (parsedItems.length === 0) { alert('ไม่พบข้อมูล item ในไฟล์'); return }

      // ราคาทุกตัวในระบบต้องมีทศนิยมจริงแค่ 2 ตำแหน่ง (ปัดขึ้น ไม่ใช่แค่ปัดตอนแสดงผล) —
      // เตือนก่อนบันทึกเพราะเป็นการเปลี่ยนค่าที่อัปโหลดจริง แต่ยังกดยืนยันเพื่ออัปโหลดต่อได้
      const impreciseCount = parsedItems.filter(i => hasExtraDecimals(i.fob_price)).length
      if (impreciseCount > 0) {
        const proceed = confirm(
          `พบ ${impreciseCount} รายการที่ราคามีทศนิยมมากกว่า 2 ตำแหน่ง\nระบบจะปัดขึ้น (round up) ให้เหลือ 2 ตำแหน่งก่อนบันทึก\n\nต้องการอัปโหลดต่อหรือไม่?`
        )
        if (!proceed) return
      }
      parsedItems = parsedItems.map(i => ({ ...i, fob_price: roundUp2(i.fob_price) }))

      if (replaceMode) {
        const { error } = await supabase.from('po_items').delete().eq('project', proj).eq('supplier', supp)
        if (error) { alert('ลบข้อมูลเดิมไม่สำเร็จ: ' + error.message); return }
      }
      const rows = parsedItems.map(item => ({
        project: proj,
        supplier: supp,
        item_code: item.item_code,
        description: item.description || null,
        fob_price: item.fob_price,
        currency: item.currency,
        document_no: item.document_no || null,
        document_date: item.document_date || null,
        file_name: file.name,
      }))
      const { error } = await supabase.from('po_items').insert(rows)
      if (error) { alert('บันทึกไม่สำเร็จ: ' + error.message); return }
      alert(`บันทึก ${parsedItems.length} รายการสำเร็จ${replaceMode ? ' (แทนที่ข้อมูลเดิม)' : ''}`)
      await loadProjects()
      if (selectedProject === proj) await loadProject(proj)
      setUploadProject('')
      setUploadSupplier('')
    } catch (e) {
      alert('เกิดข้อผิดพลาด: ' + (e as Error).message)
    } finally {
      setUploading(false)
    }
  }

  async function showHistory(item_code: string, supplier: string) {
    const { data } = await supabase
      .from('po_items').select('*')
      .eq('project', selectedProject).eq('supplier', supplier).eq('item_code', item_code)
      .order('uploaded_at', { ascending: false })
    if (data) setHistory({ item_code, supplier, entries: data as POItemDB[] })
  }

  function getRate(currency: string) {
    if (currency === 'THB') return 1
    return currency === 'USD' ? settings.usd_rate : settings.cny_rate
  }

  // Rounded up at each conversion step (not just at the final display), so
  // the FOB-THB and DDP-THB columns are each independently exact to 2
  // decimals rather than only the end-to-end product being close to it.
  function fobToThb(p: LatestPrice): number {
    return roundUp2(p.fob_price * getRate(p.currency))
  }

  function toDdpThb(s: string, p: LatestPrice): number {
    if (s === THAI_COST) return p.fob_price
    return roundUp2(fobToThb(p) * settings.ddp_multiplier)
  }

  // Per-row ranking of every non-ทุนไทย supplier present, cheapest DDP first —
  // ทุนไทย is intentionally excluded here since it's always shown as its own
  // fixed rightmost column instead of taking part in the ranking.
  function rankNonThai(row: TableRow, supplierList: string[]) {
    return supplierList
      .filter(s => s !== THAI_COST && row.prices[s])
      .map(s => {
        const p = row.prices[s]
        return { supplier: s, fob_price: p.fob_price, currency: p.currency, ddp_thb: toDdpThb(s, p) }
      })
      .sort((a, b) => a.ddp_thb - b.ddp_thb)
  }

  // Cost saving % of the cheapest non-ทุนไทย supplier vs ทุนไทย for one item —
  // percentage rather than THB so items of very different price scales are
  // compared fairly. null when either side is missing a price, or ทุนไทย's
  // price is 0 (nothing to divide by).
  function cheapestSavingPct(row: TableRow, supplierList: string[]): number | null {
    const thaiP = row.prices[THAI_COST]
    const cheapest = rankNonThai(row, supplierList)[0]
    if (!thaiP || !cheapest || thaiP.fob_price <= 0) return null
    return ((thaiP.fob_price - cheapest.ddp_thb) / thaiP.fob_price) * 100
  }

  // Sorts items by the cheapest supplier's saving % vs ทุนไทย; items with no
  // saving to compute (missing ทุนไทย or no other supplier price) sink to the
  // bottom regardless of direction.
  function sortRowsBySaving(rows: TableRow[], supplierList: string[], direction: 'asc' | 'desc'): TableRow[] {
    const withSaving = rows
      .map(row => ({ row, saving: cheapestSavingPct(row, supplierList) }))
      .filter((x): x is { row: TableRow; saving: number } => x.saving !== null)
      .sort((a, b) => direction === 'desc' ? b.saving - a.saving : a.saving - b.saving)
      .map(x => x.row)
    const withoutSaving = rows.filter(row => cheapestSavingPct(row, supplierList) === null)
    return [...withSaving, ...withoutSaving]
  }

  function buildSheetAoa(supplierList: string[], rows: TableRow[]): (string | number)[][] {
    const header = ['Item Code', 'Description',
      ...supplierList.flatMap(s => {
        if (s === THAI_COST) return [`${s} (THB)`]
        const currency = rows.find(r => r.prices[s])?.prices[s]?.currency ?? 'CNY'
        return [`${s} FOB ${currency}`, `${s} FOB THB`, `${s} DDP THB`]
      })
    ]
    const data = rows.map(row => [
      row.item_code, row.description,
      ...supplierList.flatMap(s => {
        const p = row.prices[s]
        if (s === THAI_COST) return [p ? p.fob_price : ''] as (string | number)[]
        if (!p) return ['', '', ''] as (string | number)[]
        return [p.fob_price, fobToThb(p), toDdpThb(s, p)] as (string | number)[]
      })
    ])
    return [header, ...data]
  }

  // Same fixed supplier→color map as Order Plan's export, so a supplier reads
  // as the same color in both files.
  const SUP_COLOR: Record<string, { bg: string; fg: string }> = {
    'KNCD':     { bg: 'C6EFC5', fg: '166534' },
    'LITELON':  { bg: 'FDDCB5', fg: '9A3412' },
    'MK':       { bg: 'D5B8FF', fg: '4C1D95' },
    'SGL':      { bg: 'FFF2CC', fg: '92400E' },
    'YONGGUAN': { bg: 'DCDCDC', fg: '374151' },
    'YG':       { bg: 'DCDCDC', fg: '374151' },
    'YPN':      { bg: 'BDD7EE', fg: '1E3A8A' },
  }
  const FALLBACK_BG = ['FFD0D0', 'B3E5FC', 'FEF9C3', 'E0F2FE', 'F3E8FF', 'FCE7F3']
  function supBg(s: string, supplierList: string[]) {
    return SUP_COLOR[s]?.bg ?? FALLBACK_BG[Math.max(0, supplierList.indexOf(s)) % FALLBACK_BG.length]
  }
  function supFg(s: string) {
    return SUP_COLOR[s]?.fg ?? '374151'
  }

  function downloadWorkbookBuffer(buffer: ExcelJSBuffer, filename: string) {
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url; a.download = filename; a.click()
    URL.revokeObjectURL(url)
  }

  // DDP-sorted variant: one DDP-THB column per rank (cheapest → most
  // expensive) instead of one fixed column per supplier name, since which
  // supplier is cheapest can differ row-by-row — mirrors Order Plan's
  // ranking exactly, including its color-per-supplier + legend row instead
  // of a plain supplier-name column (ทุนไทย pinned as its own fixed column
  // at the far right instead of Order Plan's leftmost placement).
  function addRankedSheet(workbook: ExcelJSWorkbook, sheetName: string, supplierList: string[], rows: TableRow[], rankCount: number) {
    const ws = workbook.addWorksheet(sheetName)
    const hasThai = supplierList.includes(THAI_COST)
    const legendSuppliers = supplierList.filter(s => s !== THAI_COST)

    const legendRow = ws.addRow(['Supplier Color:', ...(hasThai ? [THAI_COST] : []), ...legendSuppliers])
    legendRow.getCell(1).font = { bold: true }
    let col = 2
    if (hasThai) {
      const c = legendRow.getCell(col++)
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF99F6E4' } }
      c.font = { bold: true, color: { argb: 'FF0F766E' } }
      c.alignment = { horizontal: 'center' }
    }
    legendSuppliers.forEach(s => {
      const c = legendRow.getCell(col++)
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + supBg(s, supplierList) } }
      c.font = { bold: true, color: { argb: 'FF' + supFg(s) } }
      c.alignment = { horizontal: 'center' }
    })
    ws.addRow([])

    // Each rank now takes 3 columns: DDP THB, Saving vs ทุนไทย (THB), Saving vs ทุนไทย (%) —
    // all colored by that rank's supplier for the row.
    const COLS_PER_RANK = 3
    const rankLabel = (i: number) => rankCount === 1 ? 'DDP Price' : i === 0 ? 'DDP Price Cheapest' : i === rankCount - 1 ? 'DDP Price Most Expensive' : `DDP Price Rank ${i + 1}`
    const rankHeaders = Array.from({ length: rankCount }, (_, i) => {
      const label = rankLabel(i)
      return [`${label} (THB)`, `${label} — Saving vs ทุนไทย (THB)`, `${label} — Saving vs ทุนไทย (%)`]
    }).flat()
    const headers = ['Item Code', 'Description', ...rankHeaders, ...(hasThai ? ['ทุนไทย (THB)'] : [])]
    const headerRow = ws.addRow(headers)
    headerRow.font = { bold: true }
    headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } }
    ws.getColumn(1).width = 20
    ws.getColumn(2).width = 42
    headers.slice(2).forEach((_, i) => { ws.getColumn(i + 3).width = 16 })

    rows.forEach(row => {
      const ranked = rankNonThai(row, supplierList)
      const thaiPrice = row.prices[THAI_COST]
      const rankCells = Array.from({ length: rankCount }, (_, i) => {
        const r = ranked[i]
        if (!r) return ['', '', '']
        const ddpThb = r.ddp_thb // already rounded up to 2 decimals by toDdpThb
        if (!thaiPrice) return [ddpThb, '', '']
        const savingThb = roundUp2(thaiPrice.fob_price - r.ddp_thb)
        // Stored as a ratio (0.1234), not 12.34 — the cell's numFmt below
        // renders it as "12.34%" the way Excel expects native percentages.
        const savingRatio = thaiPrice.fob_price > 0 ? roundUpPercent(savingThb / thaiPrice.fob_price) : ''
        return [ddpThb, savingThb, savingRatio]
      }).flat() as (string | number)[]
      const rowData = [
        row.item_code, row.description,
        ...rankCells,
        ...(hasThai ? [thaiPrice ? thaiPrice.fob_price : ''] : []),
      ]
      const exRow = ws.addRow(rowData)
      Array.from({ length: rankCount }, (_, i) => {
        const r = ranked[i]
        if (!r) return
        for (let c = 0; c < COLS_PER_RANK; c++) {
          const cell = exRow.getCell(3 + i * COLS_PER_RANK + c)
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + supBg(r.supplier, supplierList) } }
          cell.font = { color: { argb: 'FF' + supFg(r.supplier) }, bold: true }
          if (c === 2 && typeof cell.value === 'number') cell.numFmt = '0.00%'
        }
      })
      if (hasThai && thaiPrice) {
        const cell = exRow.getCell(3 + rankCount * COLS_PER_RANK)
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF99F6E4' } }
        cell.font = { color: { argb: 'FF0F766E' }, bold: true }
      }
    })
  }

  async function exportExcel(rows: TableRow[]) {
    const supplierList = suppliers.filter(s => !excludedSuppliers.has(s))
    if (sortByDdp) {
      const workbook = new ExcelJSWorkbook()
      const rankCount = Math.max(1, supplierList.filter(s => s !== THAI_COST).length)
      const orderedRows = sortItemsBySaving === 'none' ? rows : sortRowsBySaving(rows, supplierList, sortItemsBySaving)
      addRankedSheet(workbook, 'Cost Compare', supplierList, orderedRows, rankCount)
      const buffer = await workbook.xlsx.writeBuffer()
      downloadWorkbookBuffer(buffer, `CostCompare_${selectedProject}_${new Date().toISOString().slice(0, 10)}.xlsx`)
      return
    }
    const aoa = buildSheetAoa(supplierList, rows)
    const ws = XLSX.utils.aoa_to_sheet(aoa)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Cost Compare')
    XLSX.writeFile(wb, `CostCompare_${selectedProject}_${new Date().toISOString().slice(0, 10)}.xlsx`)
  }

  function toSafeSheetName(name: string, used: Set<string>): string {
    let safe = name.replace(/[:\\/?*[\]]/g, ' ').trim().slice(0, 31) || 'Sheet'
    let n = 2
    while (used.has(safe.toLowerCase())) {
      const suffix = ` (${n++})`
      safe = safe.slice(0, 31 - suffix.length) + suffix
    }
    used.add(safe.toLowerCase())
    return safe
  }

  async function exportMultipleProjects(projectNames: string[]) {
    setExportingMulti(true)
    try {
      const usedNames = new Set<string>()
      if (sortByDdp) {
        const workbook = new ExcelJSWorkbook()
        for (const project of projectNames) {
          const { suppliers: rawSupplierList, rows } = await fetchProjectTable(project)
          const supplierList = rawSupplierList.filter(s => !excludedSuppliers.has(s))
          const rankCount = Math.max(1, supplierList.filter(s => s !== THAI_COST).length)
          const orderedRows = sortItemsBySaving === 'none' ? rows : sortRowsBySaving(rows, supplierList, sortItemsBySaving)
          addRankedSheet(workbook, toSafeSheetName(project, usedNames), supplierList, orderedRows, rankCount)
        }
        const buffer = await workbook.xlsx.writeBuffer()
        downloadWorkbookBuffer(buffer, `CostCompare_Multi_${new Date().toISOString().slice(0, 10)}.xlsx`)
        return
      }
      const wb = XLSX.utils.book_new()
      for (const project of projectNames) {
        const { suppliers: rawSupplierList, rows } = await fetchProjectTable(project)
        const supplierList = rawSupplierList.filter(s => !excludedSuppliers.has(s))
        const aoa = buildSheetAoa(supplierList, rows)
        const ws = XLSX.utils.aoa_to_sheet(aoa)
        XLSX.utils.book_append_sheet(wb, ws, toSafeSheetName(project, usedNames))
      }
      XLSX.writeFile(wb, `CostCompare_Multi_${new Date().toISOString().slice(0, 10)}.xlsx`)
    } finally {
      setExportingMulti(false)
    }
  }

  async function fetchAllPoItemsRaw(): Promise<POItemDB[]> {
    return fetchAllRows<POItemDB>((from, to) =>
      supabase.from('po_items').select('*').order('id', { ascending: true }).range(from, to)
    )
  }

  // Full upload history (every row ever saved, not just the latest per item
  // like the main Cost Compare table) — one sheet per Project+Currency so
  // USD and CNY never mix in the same table, with Supplier as a column.
  // ทุนไทย (always THB) isn't a foreign-currency quote, so it's left out.
  async function exportPriceHistory() {
    let rate: number | null = null
    if (historyCurrency !== 'separate') {
      rate = parseFloat(historyRate)
      if (!rate || rate <= 0) {
        alert('กรุณาใส่ Exchange Rate (ตัวเลขมากกว่า 0) ก่อน Export เป็นสกุลเงินเดียว')
        return
      }
    }
    setExportingHistory(true)
    try {
      const all = await fetchAllPoItemsRaw()
      // When converting to a single currency, 1 USD = `rate` CNY — a USD row
      // gets ×rate to become CNY, a CNY row gets ÷rate to become USD. Rows
      // already in the target currency pass through unchanged. wasConverted
      // marks which cells are a conversion (shown in italics) vs the
      // supplier's own quoted currency.
      const relevant: HistoryRow[] = all
        .filter(r => (r.currency === 'USD' || r.currency === 'CNY') && !excludedSuppliers.has(r.supplier))
        .map(r => {
          if (historyCurrency === 'separate' || r.currency === historyCurrency) return { ...r, wasConverted: false }
          const converted = historyCurrency === 'CNY' ? r.fob_price * rate! : r.fob_price / rate!
          return { ...r, fob_price: converted, currency: historyCurrency, wasConverted: true }
        })

      const groups = new Map<string, HistoryRow[]>()
      for (const r of relevant) {
        const key = `${r.project}|${r.currency}`
        if (!groups.has(key)) groups.set(key, [])
        groups.get(key)!.push(r)
      }
      const sortedKeys = [...groups.keys()].sort((a, b) => a.localeCompare(b))
      const ROW_SHADE = 'FFF2F2F2'
      const CONVERTED_FG = { argb: 'FF8A6D3B' }

      const workbook = new ExcelJSWorkbook()
      const usedNames = new Set<string>()
      for (const key of sortedKeys) {
        const [project, currency] = key.split('|')
        const sheetRows = groups.get(key)!

        // One row per item: item_code -> supplier -> its quotes, oldest first.
        const matrix = new Map<string, Map<string, HistoryRow[]>>()
        const descByItem = new Map<string, string>()
        const descDateByItem = new Map<string, string>()
        for (const r of sheetRows) {
          if (!matrix.has(r.item_code)) matrix.set(r.item_code, new Map())
          const supMap = matrix.get(r.item_code)!
          if (!supMap.has(r.supplier)) supMap.set(r.supplier, [])
          supMap.get(r.supplier)!.push(r)
          if (r.description) {
            const prevDate = descDateByItem.get(r.item_code)
            if (!prevDate || r.uploaded_at > prevDate) {
              descByItem.set(r.item_code, r.description)
              descDateByItem.set(r.item_code, r.uploaded_at)
            }
          }
        }
        for (const supMap of matrix.values()) {
          for (const list of supMap.values()) list.sort((a, b) => a.uploaded_at.localeCompare(b.uploaded_at))
        }

        const supplierList = [...new Set(sheetRows.map(r => r.supplier))].sort()
        // Each supplier gets as many price columns as its item with the most
        // quotes in this sheet — so the column layout is one fixed grid, and
        // an item with fewer quotes from that supplier just leaves cells blank.
        const colsPerSupplier = new Map<string, number>()
        for (const sup of supplierList) {
          let max = 1
          for (const supMap of matrix.values()) max = Math.max(max, supMap.get(sup)?.length ?? 0)
          colsPerSupplier.set(sup, max)
        }
        const itemList = [...matrix.keys()].sort((a, b) => a.localeCompare(b))
        const totalPriceCols = [...colsPerSupplier.values()].reduce((a, b) => a + b, 0)

        const ws = workbook.addWorksheet(toSafeSheetName(`${project} ${currency}`, usedNames))

        // When converting currencies, a legend row flags what the italic
        // brown cells below mean, so the sheet is self-explanatory without
        // needing this export's settings to be remembered later.
        const headerOffset = historyCurrency !== 'separate' ? 1 : 0
        if (headerOffset) {
          const otherCcy = historyCurrency === 'CNY' ? 'USD' : 'CNY'
          const legendRow = ws.addRow([
            `แปลงทุกราคาเป็น ${historyCurrency} — อัตราแลกเปลี่ยนที่ใช้: 1 USD = ${rate} CNY — ตัวเลขตัวเอียงสีน้ำตาล = แปลงมาจาก ${otherCcy} ไม่ใช่ราคาที่เสนอเป็น ${historyCurrency} โดยตรง`,
          ])
          ws.mergeCells(legendRow.number, 1, legendRow.number, 2 + totalPriceCols)
          legendRow.font = { italic: true, color: CONVERTED_FG }
        }

        const headerRow1: (string | number)[] = ['Item Code', 'Description']
        const headerRow2: (string | number)[] = ['', '']
        supplierList.forEach(sup => {
          const n = colsPerSupplier.get(sup)!
          for (let i = 0; i < n; i++) { headerRow1.push(i === 0 ? sup : ''); headerRow2.push(i + 1) }
        })
        const r1 = ws.addRow(headerRow1)
        const r2 = ws.addRow(headerRow2)
        r1.font = { bold: true }
        r2.font = { bold: true, italic: true }
        ws.mergeCells(1 + headerOffset, 1, 2 + headerOffset, 1)
        ws.mergeCells(1 + headerOffset, 2, 2 + headerOffset, 2)
        r1.getCell(1).alignment = { vertical: 'middle' }
        r1.getCell(2).alignment = { vertical: 'middle' }

        let col = 3
        supplierList.forEach(sup => {
          const n = colsPerSupplier.get(sup)!
          if (n > 1) ws.mergeCells(1 + headerOffset, col, 1 + headerOffset, col + n - 1)
          for (let c = col; c < col + n; c++) {
            const bg = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF' + supBg(sup, supplierList) } }
            const fg = { argb: 'FF' + supFg(sup) }
            const c1 = r1.getCell(c); c1.fill = bg; c1.font = { bold: true, color: fg }; c1.alignment = { horizontal: 'center' }
            const c2 = r2.getCell(c); c2.fill = bg; c2.font = { bold: true, italic: true, color: fg }; c2.alignment = { horizontal: 'center' }
          }
          col += n
        })

        ws.getColumn(1).width = 22
        ws.getColumn(2).width = 45
        for (let c = 3; c <= 2 + totalPriceCols; c++) ws.getColumn(c).width = 11

        // Oldest-to-newest price per supplier, left to right; row shading
        // alternates per item (every other item's whole row, across every
        // supplier's columns) purely to make a wide sheet easier to scan.
        itemList.forEach((code, idx) => {
          const supMap = matrix.get(code)!
          const rowData: (string | number)[] = [code, descByItem.get(code) || '']
          const convertedCols: number[] = []
          let colIdx = 2
          supplierList.forEach(sup => {
            const n = colsPerSupplier.get(sup)!
            // Once a supplier has quoted an item, every later column for it is
            // filled with its last known price instead of left blank — a run
            // of repeated values reads as "price unchanged", not "no data".
            const quotes = supMap.get(sup) ?? []
            for (let i = 0; i < n; i++) {
              colIdx++
              const q = quotes[i] ?? quotes[quotes.length - 1]
              rowData.push(q ? roundUp2(q.fob_price) : '')
              if (q?.wasConverted) convertedCols.push(colIdx)
            }
          })
          const exRow = ws.addRow(rowData)
          if (idx % 2 === 1) exRow.eachCell({ includeEmpty: true }, cell => {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ROW_SHADE } }
          })
          convertedCols.forEach(c => { exRow.getCell(c).font = { italic: true, color: CONVERTED_FG } })
        })
      }
      const buffer = await workbook.xlsx.writeBuffer()
      downloadWorkbookBuffer(buffer, `PriceHistory_${new Date().toISOString().slice(0, 10)}.xlsx`)
    } finally {
      setExportingHistory(false)
    }
  }

  function fmtDate(iso: string) {
    return new Date(iso).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
  }

  function fmtN(n: number) {
    return n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })
  }

  return (
    <div className="min-h-screen bg-gray-50">
      <NavBar onUnlock={() => setUnlocked(true)} onLock={() => setUnlocked(false)} />

      {showPasswordModal && (
        <PasswordModal
          onSuccess={() => { setShowPasswordModal(false); pendingAction?.(); setPendingAction(null) }}
          onCancel={() => { setShowPasswordModal(false); setPendingAction(null) }}
        />
      )}

      <div className="max-w-screen-2xl mx-auto px-6 py-8">
        <div className="mb-6">
          <h1 className="text-2xl font-bold text-gray-900">Cost Compare</h1>
          <p className="text-sm text-gray-500 mt-1">เปรียบเทียบราคา FOB และ DDP จากทุก Supplier ต่อ Project</p>
        </div>

        {/* Settings bar */}
        <div className="bg-white rounded-xl border border-gray-200 shadow-sm p-4 mb-6">
          <div className="flex items-center gap-6 flex-wrap">
            <span className="text-xs font-semibold text-gray-400 uppercase tracking-wide">Estimate Rates</span>
            {editSettings ? (
              <>
                <label className="flex items-center gap-1.5 text-xs text-gray-600">
                  CNY/THB:
                  <input type="text" value={settingsInput.cny_rate}
                    onChange={e => setSettingsInput(s => ({ ...s, cny_rate: e.target.value }))}
                    className="border border-gray-300 rounded px-2 py-1 w-16 outline-none focus:border-blue-400" />
                </label>
                <label className="flex items-center gap-1.5 text-xs text-gray-600">
                  USD/THB:
                  <input type="text" value={settingsInput.usd_rate}
                    onChange={e => setSettingsInput(s => ({ ...s, usd_rate: e.target.value }))}
                    className="border border-gray-300 rounded px-2 py-1 w-16 outline-none focus:border-blue-400" />
                </label>
                <label className="flex items-center gap-1.5 text-xs text-gray-600">
                  DDP ×:
                  <input type="text" value={settingsInput.ddp_multiplier}
                    onChange={e => setSettingsInput(s => ({ ...s, ddp_multiplier: e.target.value }))}
                    className="border border-gray-300 rounded px-2 py-1 w-16 outline-none focus:border-blue-400" />
                </label>
                <button onClick={saveSettings} disabled={savingSettings}
                  className="text-xs px-3 py-1.5 bg-blue-600 text-white rounded-lg hover:bg-blue-700 disabled:opacity-50">
                  {savingSettings ? 'บันทึก...' : 'บันทึก'}
                </button>
                <button onClick={() => setEditSettings(false)} className="text-xs text-gray-400 hover:text-gray-600">ยกเลิก</button>
              </>
            ) : (
              <>
                <span className="text-sm text-gray-700">CNY/THB: <strong>{settings.cny_rate}</strong></span>
                <span className="text-sm text-gray-700">USD/THB: <strong>{settings.usd_rate}</strong></span>
                <span className="text-sm text-gray-700">DDP ×: <strong>{settings.ddp_multiplier}</strong></span>
                <button
                  onClick={() => requireUnlock(() => {
                    setSettingsInput({ cny_rate: String(settings.cny_rate), usd_rate: String(settings.usd_rate), ddp_multiplier: String(settings.ddp_multiplier) })
                    setEditSettings(true)
                  })}
                  className="text-xs text-blue-500 hover:text-blue-700 ml-2">
                  แก้ไข
                </button>
              </>
            )}
          </div>
        </div>

        <div className="grid grid-cols-2 gap-6 mb-6">
          {/* Upload PO */}
          <div className="bg-white rounded-xl border border-gray-200 shadow-sm p-4">
            <p className="text-sm font-semibold text-gray-700 mb-3">อัปโหลด PO</p>
            <div className="space-y-2">
              {/* Project combobox */}
              <div className="relative">
                <input
                  type="text"
                  value={uploadProject}
                  onChange={e => setUploadProject(e.target.value)}
                  onFocus={() => setProjectOpen(true)}
                  onBlur={() => setTimeout(() => setProjectOpen(false), 150)}
                  placeholder="ชื่อ Project เช่น 7-11, PTT"
                  className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm outline-none focus:border-blue-400 pr-8"
                />
                <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-gray-400 text-xs pointer-events-none">▼</span>
                {projectOpen && (
                  <div className="absolute z-20 w-full bg-white border border-gray-200 rounded-lg shadow-lg mt-1 max-h-48 overflow-y-auto">
                    {projects
                      .filter(p => p.toLowerCase().includes(uploadProject.toLowerCase()))
                      .map(p => (
                        <button key={p} type="button"
                          onMouseDown={() => { setUploadProject(p); setProjectOpen(false) }}
                          className={`w-full text-left px-3 py-2 text-sm hover:bg-blue-50 transition-colors ${uploadProject === p ? 'bg-blue-50 text-blue-700 font-medium' : 'text-gray-700'}`}>
                          {p}
                        </button>
                      ))}
                    {uploadProject.trim() && !projects.map(p => p.toLowerCase()).includes(uploadProject.trim().toLowerCase()) && (
                      <button type="button"
                        onMouseDown={() => { setProjectOpen(false) }}
                        className="w-full text-left px-3 py-2 text-sm text-blue-600 bg-blue-50/50 border-t border-gray-100 font-medium">
                        + สร้าง Project ใหม่: &ldquo;{uploadProject.trim()}&rdquo;
                      </button>
                    )}
                    {projects.length === 0 && (
                      <div className="px-3 py-2 text-xs text-gray-400">ยังไม่มี Project — พิมพ์เพื่อสร้างใหม่</div>
                    )}
                  </div>
                )}
              </div>

              {/* Supplier combobox */}
              <div className="relative">
                <input
                  type="text"
                  value={uploadSupplier}
                  onChange={e => setUploadSupplier(e.target.value)}
                  onFocus={() => setSupplierOpen(true)}
                  onBlur={() => setTimeout(() => setSupplierOpen(false), 150)}
                  placeholder="Supplier เช่น YONGGUAN, LITELON, YPN"
                  className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm outline-none focus:border-blue-400 pr-8"
                />
                <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-gray-400 text-xs pointer-events-none">▼</span>
                {supplierOpen && (
                  <div className="absolute z-20 w-full bg-white border border-gray-200 rounded-lg shadow-lg mt-1 max-h-48 overflow-y-auto">
                    {allSuppliers
                      .filter(s => s.toLowerCase().includes(uploadSupplier.toLowerCase()))
                      .map(s => (
                        <button key={s} type="button"
                          onMouseDown={() => { setUploadSupplier(s); setSupplierOpen(false) }}
                          className={`w-full text-left px-3 py-2 text-sm hover:bg-blue-50 transition-colors ${uploadSupplier === s ? 'bg-blue-50 text-blue-700 font-medium' : 'text-gray-700'}`}>
                          {s}
                        </button>
                      ))}
                    {uploadSupplier.trim() && !allSuppliers.map(s => s.toLowerCase()).includes(uploadSupplier.trim().toLowerCase()) && (
                      <button type="button"
                        onMouseDown={() => { setSupplierOpen(false) }}
                        className="w-full text-left px-3 py-2 text-sm text-blue-600 bg-blue-50/50 border-t border-gray-100 font-medium">
                        + เพิ่ม Supplier ใหม่: &ldquo;{uploadSupplier.trim()}&rdquo;
                      </button>
                    )}
                    {allSuppliers.length === 0 && (
                      <div className="px-3 py-2 text-xs text-gray-400">ยังไม่มี Supplier — พิมพ์เพื่อเพิ่มใหม่</div>
                    )}
                  </div>
                )}
              </div>
              <button
                onClick={() => fileRef.current?.click()}
                disabled={uploading || !uploadProject.trim() || !uploadSupplier.trim()}
                className="w-full flex items-center justify-center gap-2 border-2 border-dashed border-gray-200 rounded-lg py-3 text-sm text-gray-400 hover:border-blue-300 hover:text-blue-500 disabled:opacity-40 disabled:cursor-not-allowed transition-colors">
                {uploading ? 'กำลังบันทึก...' : '+ อัปโหลดไฟล์ PO (Excel)'}
              </button>
              <input ref={fileRef} type="file" accept=".xlsx,.xls" className="hidden"
                onChange={e => { const f = e.target.files?.[0]; if (f) handleFileUpload(f); e.target.value = '' }} />
              <label className="flex items-center gap-2 cursor-pointer select-none">
                <input type="checkbox" checked={replaceMode} onChange={e => setReplaceMode(e.target.checked)}
                  className="w-3.5 h-3.5 accent-blue-600" />
                <span className="text-xs text-gray-500">แทนที่ข้อมูลเดิมของ Supplier นี้</span>
              </label>
              <p className="text-xs text-gray-400">รองรับเฉพาะ Excel (.xlsx, .xls)</p>

              {/* Upload guide */}
              <div className="border border-gray-200 rounded-lg overflow-hidden">
                <button
                  type="button"
                  onClick={() => setShowUploadGuide(v => !v)}
                  className="w-full flex items-center justify-between px-3 py-2 text-xs text-gray-500 hover:bg-gray-50 transition-colors">
                  <span className="font-medium">? คู่มือรูปแบบไฟล์ที่ระบบรองรับ</span>
                  <span className="text-gray-400">{showUploadGuide ? '▲' : '▼'}</span>
                </button>
                {showUploadGuide && (
                  <div className="px-3 pb-3 text-xs text-gray-600 space-y-3 border-t border-gray-100 pt-2.5">
                    {/* ทุนไทย */}
                    <div>
                      <p className="font-semibold text-teal-700 mb-1.5">ไฟล์ ทุนไทย (Supplier = &ldquo;ทุนไทย&rdquo;)</p>
                      <table className="w-full text-xs border-collapse">
                        <thead>
                          <tr className="bg-gray-50">
                            <th className="text-left px-2 py-1 border border-gray-200 text-gray-500 font-medium w-16">คอลัมน์</th>
                            <th className="text-left px-2 py-1 border border-gray-200 text-gray-500 font-medium">ข้อมูล</th>
                            <th className="text-left px-2 py-1 border border-gray-200 text-gray-500 font-medium">ตัวอย่าง header</th>
                          </tr>
                        </thead>
                        <tbody>
                          <tr>
                            <td className="px-2 py-1 border border-gray-200 text-center font-mono text-gray-400">ใดก็ได้</td>
                            <td className="px-2 py-1 border border-gray-200"><span className="text-red-500 font-semibold">Item Code *</span></td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Item Code, ItemCode</td>
                          </tr>
                          <tr className="bg-gray-50/50">
                            <td className="px-2 py-1 border border-gray-200 text-center font-mono text-gray-400">C (แนะนำ)</td>
                            <td className="px-2 py-1 border border-gray-200">ชื่อสินค้า</td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Description, Name, ชื่อสินค้า, รายการ</td>
                          </tr>
                          <tr>
                            <td className="px-2 py-1 border border-gray-200 text-center font-mono text-gray-400">ใดก็ได้</td>
                            <td className="px-2 py-1 border border-gray-200"><span className="text-red-500 font-semibold">ราคา THB *</span></td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Price, UNITPRICE, ราคา</td>
                          </tr>
                        </tbody>
                      </table>
                      <p className="text-gray-400 mt-1.5">* บังคับ — ถ้าไม่มี header ชื่อสินค้า ระบบใช้คอลัมน์ C อัตโนมัติ</p>
                    </div>
                    {/* Supplier PO */}
                    <div>
                      <p className="font-semibold text-blue-700 mb-1.5">ไฟล์ PO Supplier อื่น</p>
                      <table className="w-full text-xs border-collapse">
                        <thead>
                          <tr className="bg-gray-50">
                            <th className="text-left px-2 py-1 border border-gray-200 text-gray-500 font-medium">ข้อมูล</th>
                            <th className="text-left px-2 py-1 border border-gray-200 text-gray-500 font-medium">header ที่ระบบหา</th>
                          </tr>
                        </thead>
                        <tbody>
                          <tr>
                            <td className="px-2 py-1 border border-gray-200"><span className="text-red-500 font-semibold">Item Code *</span></td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Item Code</td>
                          </tr>
                          <tr className="bg-gray-50/50">
                            <td className="px-2 py-1 border border-gray-200">ชื่อสินค้า</td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Description</td>
                          </tr>
                          <tr>
                            <td className="px-2 py-1 border border-gray-200"><span className="text-red-500 font-semibold">ราคา + สกุลเงิน *</span></td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Unit Price (CNY/PC), Unit Price (USD/PC)</td>
                          </tr>
                          <tr className="bg-gray-50/50">
                            <td className="px-2 py-1 border border-gray-200">เลขที่เอกสาร</td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Document No (ในส่วนบนไฟล์)</td>
                          </tr>
                          <tr>
                            <td className="px-2 py-1 border border-gray-200">วันที่เอกสาร</td>
                            <td className="px-2 py-1 border border-gray-200 font-mono text-gray-500">Document Date (ในส่วนบนไฟล์)</td>
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Project selector */}
          <div className="bg-white rounded-xl border border-gray-200 shadow-sm p-4 self-start">
            <div className="flex items-center justify-between mb-3">
              <p className="text-sm font-semibold text-gray-700">เลือก Project</p>
              <span className="text-xs text-gray-400">ติ๊ก ☑ เพื่อเลือกหลาย Project สำหรับ Export</span>
            </div>
            {projects.length === 0 ? (
              <p className="text-sm text-gray-400">ยังไม่มี Project — อัปโหลด PO ก่อน</p>
            ) : (
              <>
                <div className="flex flex-wrap gap-2">
                  {projects.map(p => (
                    <div key={p} className="flex items-center gap-1">
                      <input
                        type="checkbox"
                        checked={exportProjects.has(p)}
                        onChange={() => setExportProjects(prev => {
                          const next = new Set(prev)
                          next.has(p) ? next.delete(p) : next.add(p)
                          return next
                        })}
                        title="เลือกสำหรับ Export หลาย Project"
                        className="w-3.5 h-3.5 accent-green-600"
                      />
                      <button onClick={() => loadProject(p)}
                        className={`px-3 py-1.5 rounded-full text-sm font-medium border transition-colors ${
                          selectedProject === p
                            ? 'bg-blue-600 text-white border-blue-600'
                            : 'bg-white text-gray-600 border-gray-300 hover:border-blue-400 hover:text-blue-600'
                        }`}>
                        {p}
                      </button>
                    </div>
                  ))}
                </div>
                {exportProjects.size > 0 && (
                  <button
                    onClick={() => exportMultipleProjects([...exportProjects])}
                    disabled={exportingMulti}
                    className="mt-3 flex items-center gap-1.5 px-3 py-1.5 bg-green-600 text-white text-sm rounded-lg hover:bg-green-700 disabled:opacity-50 transition-colors">
                    {exportingMulti ? 'กำลัง Export...' : `↓ Export ${exportProjects.size} Project ที่เลือก`}
                  </button>
                )}
                <div className="mt-3 flex items-center gap-2 flex-wrap">
                  <select
                    value={historyCurrency}
                    onChange={e => setHistoryCurrency(e.target.value as 'separate' | 'USD' | 'CNY')}
                    className="border border-gray-300 rounded-lg px-2 py-1.5 text-xs text-gray-600 outline-none focus:border-indigo-400">
                    <option value="separate">แยกตามสกุลเดิม (USD/CNY)</option>
                    <option value="USD">แปลงเป็น USD ทั้งหมด</option>
                    <option value="CNY">แปลงเป็น CNY ทั้งหมด</option>
                  </select>
                  {historyCurrency !== 'separate' && (
                    <label className="flex items-center gap-1.5 text-xs text-gray-600">
                      1 USD =
                      <input type="text" value={historyRate} onChange={e => setHistoryRate(e.target.value)}
                        placeholder="เช่น 7.2"
                        className="border border-gray-300 rounded px-2 py-1 w-16 outline-none focus:border-indigo-400" />
                      CNY
                    </label>
                  )}
                  <button
                    onClick={exportPriceHistory}
                    disabled={exportingHistory}
                    title="Export ประวัติราคาทุกครั้งที่อัปโหลด (ไม่ใช่แค่ราคาล่าสุด) — 1 sheet ต่อ Project (+สกุลเงิน ถ้าไม่แปลง) ทุก Project"
                    className="flex items-center gap-1.5 px-3 py-1.5 bg-indigo-600 text-white text-sm rounded-lg hover:bg-indigo-700 disabled:opacity-50 transition-colors">
                    {exportingHistory ? 'กำลัง Export...' : '↓ Export ประวัติราคา'}
                  </button>
                </div>
                {allSuppliers.length > 0 && (
                  <div className="mt-4 pt-3 border-t border-gray-100">
                    <p className="text-xs font-semibold text-gray-500 mb-2">
                      ไม่รวม Supplier ตอน Export (ติ๊กเพื่อไม่เอา){excludedSuppliers.size > 0 && ` — ไม่รวม ${excludedSuppliers.size} รายการ`}
                    </p>
                    <div className="flex flex-wrap gap-1.5">
                      {allSuppliers.map(s => (
                        <button key={s} type="button"
                          onClick={() => setExcludedSuppliers(prev => {
                            const next = new Set(prev)
                            next.has(s) ? next.delete(s) : next.add(s)
                            return next
                          })}
                          title="ติ๊กเพื่อไม่รวม supplier นี้ตอน Export"
                          className={`px-2.5 py-1 rounded-full text-xs font-medium border transition-colors ${
                            excludedSuppliers.has(s)
                              ? 'bg-red-50 text-red-400 border-red-200 line-through'
                              : 'bg-white text-gray-500 border-gray-300 hover:border-red-300 hover:text-red-500'
                          }`}>
                          {s}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </>
            )}
          </div>
        </div>

        {/* Compare table */}
        {selectedProject && (
          <>
            <div className="mb-3 flex items-center gap-3 flex-wrap">
              <h2 className="text-base font-semibold text-gray-800">Project: {selectedProject}</h2>
              <span className="text-xs text-gray-400">
                {search
                  ? `${tableRows.filter(r => (r.item_code + ' ' + r.description).toLowerCase().includes(search.toLowerCase())).length} / ${tableRows.length} รายการ`
                  : `${tableRows.length} รายการ`}
              </span>
              <button
                onClick={() => setSortByDdp(v => !v)}
                title="เรียงคอลัมน์ Supplier ตามราคา DDP จากถูกไปแพง (ทุนไทย อยู่ขวาสุดเสมอ)"
                className={`px-3 py-1.5 rounded-lg text-sm font-medium border transition-colors ${
                  sortByDdp
                    ? 'bg-amber-500 text-white border-amber-500'
                    : 'bg-white text-gray-600 border-gray-300 hover:border-amber-400 hover:text-amber-600'
                }`}>
                {sortByDdp ? '✓ เรียงตาม DDP (ถูก→แพง)' : 'เรียงตาม DDP (ถูก→แพง)'}
              </button>
              {sortByDdp && (
                <div className="flex items-center gap-1 border border-gray-300 rounded-lg p-0.5" title="เรียงลำดับ item ใน Export ตาม % Cost Saving ของ supplier ที่ถูกที่สุด เทียบกับทุนไทย">
                  {([
                    ['none', 'ไม่เรียง'],
                    ['desc', 'Saving มาก→น้อย'],
                    ['asc', 'Saving น้อย→มาก'],
                  ] as const).map(([val, label]) => (
                    <button key={val}
                      onClick={() => setSortItemsBySaving(val)}
                      className={`px-2.5 py-1 rounded-md text-xs font-medium transition-colors ${
                        sortItemsBySaving === val
                          ? 'bg-teal-600 text-white'
                          : 'text-gray-500 hover:bg-gray-100'
                      }`}>
                      {label}
                    </button>
                  ))}
                </div>
              )}
              <input
                type="text" value={search} onChange={e => setSearch(e.target.value)}
                placeholder="ค้นหา เช่น Pole, Connector..."
                className="ml-auto border border-gray-300 rounded-lg px-3 py-1.5 text-sm outline-none focus:border-blue-400 w-56" />
              {tableRows.length > 0 && (
                <button
                  onClick={() => {
                    const filtered = search
                      ? tableRows.filter(r => (r.item_code + ' ' + r.description).toLowerCase().includes(search.toLowerCase()))
                      : tableRows
                    exportExcel(filtered)
                  }}
                  className="flex items-center gap-1.5 px-3 py-1.5 bg-green-600 text-white text-sm rounded-lg hover:bg-green-700 transition-colors">
                  ↓ Export Excel
                </button>
              )}
            </div>
            <div className="bg-white rounded-xl border border-gray-200 shadow-sm overflow-auto">
              {loadingTable ? (
                <div className="text-center py-12 text-gray-400">กำลังโหลด...</div>
              ) : tableRows.length === 0 ? (
                <div className="text-center py-12 text-gray-400">ไม่มีข้อมูลสำหรับ Project นี้</div>
              ) : (() => {
                const filteredRows = search
                  ? tableRows.filter(r => (r.item_code + ' ' + r.description).toLowerCase().includes(search.toLowerCase()))
                  : tableRows
                return filteredRows.length === 0 ? (
                  <div className="text-center py-12 text-gray-400">ไม่พบรายการที่ตรงกับ "{search}"</div>
                ) : (
                sortByDdp ? (() => {
                  const rankCount = Math.max(1, suppliers.filter(s => s !== THAI_COST).length)
                  const hasThai = suppliers.includes(THAI_COST)
                  return (
                  <table className="text-xs border-collapse" style={{ minWidth: 420 + rankCount * 160 + (hasThai ? 120 : 0) }}>
                    <thead>
                      <tr className="bg-gray-800 text-white">
                        <th className="px-3 py-2.5 text-left sticky left-0 z-30 bg-gray-800 border-r border-gray-600 whitespace-nowrap" style={{ minWidth: 160 }}>
                          Item Code
                        </th>
                        <th className="px-3 py-2.5 text-left sticky z-30 bg-gray-800 border-r border-gray-600" style={{ minWidth: 240, left: 160 }}>
                          Description
                        </th>
                        {Array.from({ length: rankCount }, (_, i) => (
                          <th key={i} className="px-3 py-2 text-center border-l border-gray-600 whitespace-nowrap" style={{ minWidth: 150 }}>
                            {rankCount === 1 ? 'DDP' : i === 0 ? 'DDP 1 (ถูกสุด)' : i === rankCount - 1 ? `DDP ${i + 1} (แพงสุด)` : `DDP ${i + 1}`}
                          </th>
                        ))}
                        {hasThai && (
                          <th className="px-3 py-2 text-center border-l border-gray-600 whitespace-nowrap" style={{ minWidth: 110 }}>
                            <div className="flex items-center justify-center gap-2">
                              <span className="font-semibold">{THAI_COST}</span>
                              <button
                                onClick={() => requireUnlock(() => openManageModal(THAI_COST))}
                                title="จัดการไฟล์ที่อัปโหลด"
                                className="text-gray-400 hover:text-white transition-colors text-xs leading-none">
                                ⋯
                              </button>
                            </div>
                            <div className="font-normal text-gray-400 text-xs">
                              {supplierDates[THAI_COST] ? `as of ${fmtDate(supplierDates[THAI_COST])}` : '—'}
                            </div>
                          </th>
                        )}
                      </tr>
                    </thead>
                    <tbody>
                      {filteredRows.map(row => {
                        const ddpValues = suppliers
                          .filter(s => row.prices[s])
                          .map(s => ({ s, ddp: toDdpThb(s, row.prices[s]) }))
                        const minDdp = ddpValues.length > 1 ? Math.min(...ddpValues.map(v => v.ddp)) : null
                        const ranked = rankNonThai(row, suppliers)
                        const thaiP = row.prices[THAI_COST]

                        return (
                          <tr key={row.item_code} className="border-b border-gray-100 hover:bg-blue-50/20 group">
                            <td className="px-3 py-2 font-mono text-gray-800 sticky left-0 bg-white group-hover:bg-blue-50 z-10 border-r border-gray-100 whitespace-nowrap">
                              {row.item_code}
                            </td>
                            <td className="px-3 py-2 text-gray-600 sticky bg-white group-hover:bg-blue-50 z-10 border-r border-gray-200" style={{ left: 160 }}>
                              {row.description}
                            </td>
                            {Array.from({ length: rankCount }, (_, i) => {
                              const r = ranked[i]
                              if (!r) return <td key={i} className="px-3 py-2 text-center text-gray-200 border-l border-gray-100">—</td>
                              const isBest = minDdp !== null && Math.abs(r.ddp_thb - minDdp) < 0.005
                              return (
                                <td key={i}
                                  className="px-3 py-2 border-l border-gray-100 cursor-pointer hover:bg-blue-50/40"
                                  onClick={() => showHistory(row.item_code, r.supplier)}>
                                  <div className="flex items-center justify-between gap-2">
                                    <span className="text-gray-400 text-[11px] truncate max-w-[70px]" title={r.supplier}>{r.supplier}</span>
                                    <span className={`font-semibold ${isBest ? 'text-green-600' : 'text-gray-700'}`}>{fmtN(r.ddp_thb)}</span>
                                  </div>
                                </td>
                              )
                            })}
                            {hasThai && (
                              thaiP ? (() => {
                                const isBest = minDdp !== null && Math.abs(thaiP.fob_price - minDdp) < 0.005
                                return (
                                  <td
                                    className={`px-3 py-2 text-right font-semibold border-l border-gray-100 cursor-pointer hover:underline ${isBest ? 'text-green-600 bg-green-50' : 'text-gray-700'}`}
                                    onClick={() => showHistory(row.item_code, THAI_COST)}>
                                    {fmtN(thaiP.fob_price)}
                                  </td>
                                )
                              })() : <td className="px-3 py-2 text-center text-gray-200 border-l border-gray-100">—</td>
                            )}
                          </tr>
                        )
                      })}
                    </tbody>
                  </table>
                  )
                })() : (
                <table className="text-xs border-collapse" style={{ minWidth: 420 + suppliers.length * 270 }}>
                  <thead>
                    <tr className="bg-gray-800 text-white">
                      <th className="px-3 py-2.5 text-left sticky left-0 z-30 bg-gray-800 border-r border-gray-600 whitespace-nowrap"
                          rowSpan={2} style={{ minWidth: 160 }}>
                        Item Code
                      </th>
                      <th className="px-3 py-2.5 text-left sticky z-30 bg-gray-800 border-r border-gray-600"
                          rowSpan={2} style={{ minWidth: 240, left: 160 }}>
                        Description
                      </th>
                      {suppliers.map(s => (
                        <th key={s} colSpan={s === THAI_COST ? 1 : 3} className="px-3 py-2 text-center border-l border-gray-600">
                          <div className="flex items-center justify-center gap-2">
                            <span className="font-semibold">{s}</span>
                            <button
                              onClick={() => requireUnlock(() => openManageModal(s))}
                              title="จัดการไฟล์ที่อัปโหลด"
                              className="text-gray-400 hover:text-white transition-colors text-xs leading-none">
                              ⋯
                            </button>
                          </div>
                          <div className="font-normal text-gray-400 text-xs">
                            {supplierDates[s] ? `as of ${fmtDate(supplierDates[s])}` : '—'}
                          </div>
                        </th>
                      ))}
                    </tr>
                    <tr className="bg-gray-700 text-gray-300">
                      {suppliers.map(s => {
                        if (s === THAI_COST) return (
                          <th key={s} className="px-3 py-1.5 text-right border-l border-r border-gray-600 whitespace-nowrap" style={{ minWidth: 100 }}>
                            ราคา THB
                          </th>
                        )
                        const currency = tableRows.find(r => r.prices[s])?.prices[s]?.currency ?? '?'
                        return (
                          <Fragment key={s}>
                            <th className="px-3 py-1.5 text-right border-l border-gray-600 whitespace-nowrap" style={{ minWidth: 80 }}>
                              FOB {currency}
                            </th>
                            <th className="px-3 py-1.5 text-right whitespace-nowrap" style={{ minWidth: 90 }}>
                              FOB THB
                            </th>
                            <th className="px-3 py-1.5 text-right border-r border-gray-600 whitespace-nowrap" style={{ minWidth: 90 }}>
                              DDP THB
                            </th>
                          </Fragment>
                        )
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRows.map(row => {
                      const ddpValues = suppliers
                        .filter(s => row.prices[s])
                        .map(s => ({ s, ddp: toDdpThb(s, row.prices[s]) }))
                      const minDdp = ddpValues.length > 1 ? Math.min(...ddpValues.map(v => v.ddp)) : null

                      return (
                        <tr key={row.item_code} className="border-b border-gray-100 hover:bg-blue-50/20 group">
                          <td className="px-3 py-2 font-mono text-gray-800 sticky left-0 bg-white group-hover:bg-blue-50 z-10 border-r border-gray-100 whitespace-nowrap">
                            {row.item_code}
                          </td>
                          <td className="px-3 py-2 text-gray-600 sticky bg-white group-hover:bg-blue-50 z-10 border-r border-gray-200" style={{ left: 160 }}>
                            {row.description}
                          </td>
                          {suppliers.map(s => {
                            const p = row.prices[s]
                            if (s === THAI_COST) {
                              if (!p) return <td key={s} className="px-3 py-2 text-center text-gray-200 border-l border-r border-gray-100">—</td>
                              const isBest = minDdp !== null && Math.abs(p.fob_price - minDdp) < 0.005
                              return (
                                <td key={s}
                                  className={`px-3 py-2 text-right font-semibold border-l border-r border-gray-100 cursor-pointer hover:underline ${isBest ? 'text-green-600 bg-green-50' : 'text-gray-700'}`}
                                  onClick={() => showHistory(row.item_code, s)}>
                                  {fmtN(p.fob_price)}
                                </td>
                              )
                            }
                            if (!p) return (
                              <Fragment key={s}>
                                <td className="px-3 py-2 text-center text-gray-200 border-l border-gray-100">—</td>
                                <td className="px-3 py-2 text-center text-gray-400">—</td>
                                <td className="px-3 py-2 text-center text-gray-200 border-r border-gray-100">—</td>
                              </Fragment>
                            )
                            const fobThb = fobToThb(p)
                            const ddpThb = toDdpThb(s, p)
                            const isBest = minDdp !== null && Math.abs(ddpThb - minDdp) < 0.005
                            return (
                              <Fragment key={s}>
                                <td
                                  className="px-3 py-2 text-right font-medium text-gray-700 border-l border-gray-100 cursor-pointer hover:text-blue-600 hover:underline"
                                  onClick={() => showHistory(row.item_code, s)}>
                                  {fmtN(p.fob_price)}
                                </td>
                                <td className="px-3 py-2 text-right text-gray-500">
                                  {fmtN(fobThb)}
                                </td>
                                <td className={`px-3 py-2 text-right font-semibold border-r border-gray-100 ${isBest ? 'text-green-600 bg-green-50' : 'text-gray-700'}`}>
                                  {fmtN(ddpThb)}
                                </td>
                              </Fragment>
                            )
                          })}
                        </tr>
                      )
                    })}
                  </tbody>
                </table>
                ))
              })()}
            </div>
          </>
        )}
      </div>

      {/* Manage Uploads Modal */}
      {managingSupplier && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg">
            <div className="flex items-center justify-between p-5 border-b border-gray-100">
              <div>
                <h3 className="font-semibold text-gray-800">จัดการไฟล์ที่อัปโหลด</h3>
                <p className="text-xs text-gray-500 mt-0.5">{selectedProject} — {managingSupplier}</p>
              </div>
              <button onClick={() => setManagingSupplier(null)} className="text-gray-300 hover:text-gray-500 text-xl">✕</button>
            </div>
            <div className="p-5 overflow-auto max-h-[60vh]">
              {loadingBatches ? (
                <p className="text-sm text-gray-400 text-center py-6">กำลังโหลด...</p>
              ) : batches.length === 0 ? (
                <p className="text-sm text-gray-400 text-center py-6">ไม่มีข้อมูล</p>
              ) : (
                <table className="w-full text-sm">
                  <thead>
                    <tr className="text-gray-400 text-xs border-b border-gray-100">
                      <th className="pb-2 text-left font-medium">อัปโหลดเมื่อ</th>
                      <th className="pb-2 text-left font-medium">Document</th>
                      <th className="pb-2 text-right font-medium">จำนวน item</th>
                      <th className="pb-2"></th>
                    </tr>
                  </thead>
                  <tbody>
                    {batches.map((b, i) => (
                      <tr key={b.uploaded_at} className={`border-b border-gray-50 ${i === 0 ? 'font-medium' : 'text-gray-500'}`}>
                        <td className="py-2.5">{fmtDate(b.uploaded_at)}</td>
                        <td className="py-2.5 text-xs">{b.file_name || '—'}</td>
                        <td className="py-2.5 text-right">{b.count}</td>
                        <td className="py-2.5 text-right">
                          <button
                            onClick={() => {
                              if (confirm(`ลบไฟล์ที่อัปโหลดเมื่อ ${fmtDate(b.uploaded_at)} (${b.count} รายการ)?`))
                                deleteBatch(managingSupplier, b.uploaded_at)
                            }}
                            disabled={deletingBatch === b.uploaded_at}
                            className="text-xs text-red-400 hover:text-red-600 disabled:opacity-40">
                            {deletingBatch === b.uploaded_at ? 'กำลังลบ...' : 'ลบ'}
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        </div>
      )}

      {/* History Modal */}
      {history && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg">
            <div className="flex items-center justify-between p-5 border-b border-gray-100">
              <div>
                <h3 className="font-semibold text-gray-800">ประวัติราคา</h3>
                <p className="text-xs text-gray-500 mt-0.5">{history.supplier} — {history.item_code}</p>
              </div>
              <button onClick={() => setHistory(null)} className="text-gray-300 hover:text-gray-500 text-xl">✕</button>
            </div>
            <div className="p-5 overflow-auto max-h-[60vh]">
              <table className="w-full text-sm">
                <thead>
                  <tr className="text-gray-400 text-xs border-b border-gray-100">
                    <th className="pb-2 text-left font-medium">บันทึกเมื่อ</th>
                    <th className="pb-2 text-left font-medium">Document</th>
                    {history.supplier === THAI_COST
                      ? <th className="pb-2 text-right font-medium">ราคา THB</th>
                      : <><th className="pb-2 text-right font-medium">FOB Price</th><th className="pb-2 text-right font-medium">DDP THB</th></>
                    }
                  </tr>
                </thead>
                <tbody>
                  {history.entries.map((e, i) => (
                    <tr key={e.id} className={`border-b border-gray-50 ${i === 0 ? 'font-medium' : 'text-gray-500'}`}>
                      <td className="py-2">{fmtDate(e.uploaded_at)}</td>
                      <td className="py-2 text-xs">{e.file_name || e.document_no || '—'}</td>
                      {history.supplier === THAI_COST
                        ? <td className="py-2 text-right font-semibold text-teal-700">{fmtN(roundUp2(e.fob_price))} THB</td>
                        : <><td className="py-2 text-right">{fmtN(roundUp2(e.fob_price))} {e.currency}</td>
                           <td className="py-2 text-right font-semibold">{fmtN(roundUp2(roundUp2(e.fob_price * getRate(e.currency)) * settings.ddp_multiplier))}</td></>
                      }
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
