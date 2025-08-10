import React, { useEffect, useMemo, useRef, useState } from 'react'
// Use styled build for formatting exported sheets
import * as XLSX from 'xlsx-js-style'

const emptyRow = () => ({
  itemName: '',
  quantity: '',
  unitPrice: '',
  gstRate: '',
  gstAmount: '',
  totalAmount: '',
  date: '',
  itemNumber: '',
})

// IndexedDB helpers for report history
const DB_NAME = 'reportsDB'
const STORE_NAME = 'summaries'
const FOLDER_HANDLE_STORE = 'folderHandleStore'
const DB_VERSION = 2
let cachedDb = null

function openReportsDB() {
  if (cachedDb) return Promise.resolve(cachedDb)
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION)
    req.onupgradeneeded = () => {
      const db = req.result
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' })
        store.createIndex('by_timestamp', 'timestamp', { unique: false })
      }
      if (!db.objectStoreNames.contains(FOLDER_HANDLE_STORE)) {
        db.createObjectStore(FOLDER_HANDLE_STORE, { keyPath: 'key' })
      }
    }
    req.onsuccess = () => {
      cachedDb = req.result
      resolve(cachedDb)
    }
    req.onerror = () => reject(req.error)
  })
}

async function idbAddSummary(record) {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite')
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.objectStore(STORE_NAME).put(record)
  })
}

async function idbGetAllSummaries() {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly')
    const store = tx.objectStore(STORE_NAME)
    const req = store.getAll()
    req.onsuccess = () => {
      const items = Array.isArray(req.result) ? req.result : []
      // sort newest first
      items.sort((a, b) => (b.timestamp || 0) - (a.timestamp || 0))
      resolve(items)
    }
    req.onerror = () => reject(req.error)
  })
}

async function idbGetSummary(id) {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly')
    const req = tx.objectStore(STORE_NAME).get(id)
    req.onsuccess = () => resolve(req.result)
    req.onerror = () => reject(req.error)
  })
}

async function idbDeleteSummary(id) {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite')
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.objectStore(STORE_NAME).delete(id)
  })
}

async function idbClearAll() {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite')
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.objectStore(STORE_NAME).clear()
  })
}

// Folder handle persistence
async function idbSaveFolderHandle(handle) {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(FOLDER_HANDLE_STORE, 'readwrite')
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.objectStore(FOLDER_HANDLE_STORE).put({ key: 'selectedFolder', handle })
  })
}

async function idbGetFolderHandle() {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(FOLDER_HANDLE_STORE, 'readonly')
    const req = tx.objectStore(FOLDER_HANDLE_STORE).get('selectedFolder')
    req.onsuccess = () => resolve(req.result?.handle || null)
    req.onerror = () => reject(req.error)
  })
}

async function idbClearFolderHandle() {
  const db = await openReportsDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(FOLDER_HANDLE_STORE, 'readwrite')
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.objectStore(FOLDER_HANDLE_STORE).delete('selectedFolder')
  })
}

function normalizeName(name) {
  return String(name || '').trim().toLowerCase()
}

function parseNumber(v) {
  if (v === undefined || v === null || v === '') return 0
  const n = Number(String(v).toString().replace(/[%,\s,]/g, ''))
  return Number.isFinite(n) ? n : 0
}

function excelSerialToDateString(n) {
  const epoch = new Date(Date.UTC(1899, 11, 30))
  const d = new Date(epoch.getTime() + n * 86400000)
  const y = d.getUTCFullYear()
  const m = String(d.getUTCMonth() + 1).padStart(2, '0')
  const day = String(d.getUTCDate()).padStart(2, '0')
  return `${y}-${m}-${day}`
}

function normalizeDateString(raw) {
  if (!raw && raw !== 0) return ''
  if (typeof raw === 'number') return excelSerialToDateString(raw)
  const s = String(raw).trim()
  const m1 = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})$/)
  if (m1) {
    const d = m1[1].padStart(2, '0')
    const m = m1[2].padStart(2, '0')
    const y = m1[3].length === 2 ? `20${m1[3]}` : m1[3]
    return `${y}-${m}-${d}`
  }
  const d = new Date(s)
  if (!isNaN(d.getTime())) {
    const y = d.getFullYear()
    const m = String(d.getMonth() + 1).padStart(2, '0')
    const day = String(d.getDate()).padStart(2, '0')
    return `${y}-${m}-${day}`
  }
  return ''
}

function groupPurchases(rows) {
  const map = new Map()
  for (const r of rows) {
    const key = normalizeName(r.itemName || r['Item Name'] || r['item name'])
    if (!key) continue
    const qty = parseNumber(r.quantity || r['Quantity'])
    const gstPaid = parseNumber(
      r.gstAmount || r['GST Amount'] || r['GST Paid'] || r['GST']
    )
    const unitPrice = parseNumber(r.unitPrice || r['Unit Price'] || r['Unit price'] || r['UNIT PRICE'])
    let gstRate = parseNumber(r.gstRate || r['GST Rate'] || r['GST Rate (%)'] || r['Gst Rate (%)'])
    const dateStr = normalizeDateString(r.date || r['Date'])
    const itemNumber = (r.itemNumber || r['Item Number'] || r['Item No'] || r['Item #'] || '').toString().trim()
    const prev =
      map.get(key) || {
        itemName: r.itemName || r['Item Name'],
        qtyBought: 0,
        gstPaid: 0,
        firstPurchaseDate: '',
        unitPriceNumerator: 0,
        unitPriceDenominator: 0,
        gstBaseValue: 0,
        gstRateWeightedNumerator: 0,
        gstRateWeightedDenominator: 0,
        itemNumber: itemNumber || '',
      }
    prev.qtyBought += qty
    prev.gstPaid += gstPaid
    prev.itemName = prev.itemName || r.itemName || r['Item Name']
    if (dateStr) {
      if (!prev.firstPurchaseDate || dateStr < prev.firstPurchaseDate) prev.firstPurchaseDate = dateStr
    }
    if (unitPrice > 0 && qty > 0) {
      prev.unitPriceNumerator += unitPrice * qty
      prev.unitPriceDenominator += qty
      prev.gstBaseValue += unitPrice * qty
    }
    // Derive GST rate from GST Amount and base if not explicitly provided
    if ((!gstRate || gstRate <= 0) && gstPaid > 0 && unitPrice > 0 && qty > 0) {
      const base = unitPrice * qty
      if (base > 0) gstRate = (gstPaid / base) * 100
    }
    if (gstRate > 0 && qty > 0) {
      prev.gstRateWeightedNumerator += gstRate * qty
      prev.gstRateWeightedDenominator += qty
    }
    if (itemNumber && !prev.itemNumber) prev.itemNumber = itemNumber
    map.set(key, prev)
  }
  return [...map.values()]
}

function groupConsumption(rows) {
  const map = new Map()
  for (const r of rows) {
    const key = normalizeName(r.itemName || r['Item Name'] || r['item name'])
    if (!key) continue
    const qty = parseNumber(r.quantity || r['Quantity'])
    const gstUsed = parseNumber(
      r.gstAmount || r['GST Amount'] || r['GST Used'] || r['GST']
    )
    const dateStr = normalizeDateString(r.date || r['Date'])
    const prev =
      map.get(key) || {
        itemName: r.itemName || r['Item Name'],
        qtyConsumed: 0,
        gstUsed: 0,
        consumeDates: new Set(),
        latestConsumeDate: '',
      }
    prev.qtyConsumed += qty
    prev.gstUsed += gstUsed
    prev.itemName = prev.itemName || r.itemName || r['Item Name']
    if (dateStr) {
      prev.consumeDates.add(dateStr)
      if (!prev.latestConsumeDate || dateStr > prev.latestConsumeDate) prev.latestConsumeDate = dateStr
    }
    map.set(key, prev)
  }
  return [...map.values()].map((v) => ({ ...v, consumeDates: Array.from(v.consumeDates || []) }))
}

function App() {
  const [master, setMaster] = useState([])
  const [purchaseForm, setPurchaseForm] = useState(emptyRow())
  const [consumeForm, setConsumeForm] = useState(emptyRow())
  const [error, setError] = useState('')
  const [info, setInfo] = useState('')
  const fileInputPurchase = useRef(null)
  const fileInputConsume = useRef(null)
  const [purchaseLog, setPurchaseLog] = useState([])
  const [consumeLog, setConsumeLog] = useState([])
  const [history, setHistory] = useState([])
  const [historyLoading, setHistoryLoading] = useState(false)
  const [historyError, setHistoryError] = useState('')
  const [showHistory, setShowHistory] = useState(true)
  const [historyLimit, setHistoryLimit] = useState(5)
  const [autoSaveSupported] = useState(typeof window !== 'undefined' && 'showDirectoryPicker' in window)
  const [autoSaveEnabled, setAutoSaveEnabled] = useState(false)
  const [folderHandle, setFolderHandle] = useState(null)
  const [folderPath, setFolderPath] = useState('')

  // Restore last session from localStorage (no DB needed)
  useEffect(() => {
    try {
      const saved = localStorage.getItem('gstm_master_v1')
      if (saved) setMaster(JSON.parse(saved))
    } catch (e) {
      // ignore
    }
  }, [])

  // Persist master to localStorage whenever it changes
  useEffect(() => {
    try {
      localStorage.setItem('gstm_master_v1', JSON.stringify(master))
    } catch (e) {
      // ignore quota errors
    }
  }, [master])

  // Load history from IndexedDB on mount
  useEffect(() => {
    let cancelled = false
    ;(async () => {
      setHistoryLoading(true)
      setHistoryError('')
      try {
        const items = await idbGetAllSummaries()
        if (!cancelled) setHistory(items)
        // Load folder handle if available
        if (autoSaveSupported) {
          try {
            const savedHandle = await idbGetFolderHandle()
            if (savedHandle) {
              const perm = await savedHandle.queryPermission({ mode: 'readwrite' })
              if (perm === 'granted') {
                if (!cancelled) {
                  setFolderHandle(savedHandle)
                  setAutoSaveEnabled(true)
                  setFolderPath(savedHandle.name || 'Selected Folder')
                }
              }
            }
          } catch {}
        }
      } catch (e) {
        if (!cancelled) setHistoryError('Failed to load history')
      } finally {
        if (!cancelled) setHistoryLoading(false)
      }
    })()
    return () => { cancelled = true }
  }, [])

  const calculatedMaster = useMemo(() => {
    return master.map((m) => {
      const quantityRemaining = Math.max(0, (m.quantityBought || 0) - (m.quantityConsumed || 0))
      const remainingGst = Math.max(0, (m.gstPaid || 0) - (m.gstUsed || 0))
      const avgUnitPrice = (m.unitPriceNumerator || 0) > 0 && (m.unitPriceDenominator || 0) > 0
        ? (m.unitPriceNumerator / m.unitPriceDenominator)
        : 0
      const avgGstRate = (m.gstRateWeightedNumerator || 0) > 0 && (m.gstRateWeightedDenominator || 0) > 0
        ? (m.gstRateWeightedNumerator / m.gstRateWeightedDenominator)
        : 0
      const totalValue = quantityRemaining * avgUnitPrice
      // simple low-stock rule: <=10% of purchased qty left
      const lowStock = quantityRemaining <= ((m.quantityBought || 0) * 0.1)
      const status = lowStock ? 'Low Stock' : 'OK'
      return { ...m, quantityRemaining, remainingGst, avgUnitPrice, avgGstRate, totalValue, status }
    })
  }, [master])

  function upsertMaster(update) {
    setMaster((prev) => {
      const map = new Map(prev.map((r) => [normalizeName(r.itemName), { ...r }]))
      for (const u of update) {
        const key = normalizeName(u.itemName)
        const existing = map.get(key) || {
          itemName: u.itemName,
          quantityBought: 0,
          gstPaid: 0,
          quantityConsumed: 0,
          gstUsed: 0,
          firstPurchaseDate: '',
          consumeDates: [],
          latestConsumeDate: '',
          unitPriceNumerator: 0,
          unitPriceDenominator: 0,
          gstRateWeightedNumerator: 0,
          gstRateWeightedDenominator: 0,
          itemNumber: '',
        }
        if (u.qtyBought) existing.quantityBought += u.qtyBought
        if (u.gstPaid) existing.gstPaid += u.gstPaid
        if (u.qtyConsumed) existing.quantityConsumed += u.qtyConsumed
        if (u.gstUsed) existing.gstUsed += u.gstUsed
        if (u.firstPurchaseDate) {
          if (!existing.firstPurchaseDate || u.firstPurchaseDate < existing.firstPurchaseDate) {
            existing.firstPurchaseDate = u.firstPurchaseDate
          }
        }
        if (u.consumeDates && u.consumeDates.length) {
          const set = new Set([...(existing.consumeDates || []), ...u.consumeDates])
          existing.consumeDates = Array.from(set)
        }
        if (u.latestConsumeDate) {
          if (!existing.latestConsumeDate || u.latestConsumeDate > existing.latestConsumeDate) {
            existing.latestConsumeDate = u.latestConsumeDate
          }
        }
        if (u.unitPriceNumerator) existing.unitPriceNumerator += u.unitPriceNumerator
        if (u.unitPriceDenominator) existing.unitPriceDenominator += u.unitPriceDenominator
        if (u.gstRateWeightedNumerator) existing.gstRateWeightedNumerator += u.gstRateWeightedNumerator
        if (u.gstRateWeightedDenominator) existing.gstRateWeightedDenominator += u.gstRateWeightedDenominator

        // capture item number if provided (preserve existing if already set)
        if (u.itemNumber && !existing.itemNumber) existing.itemNumber = u.itemNumber

        // validations: consumed cannot exceed bought
        if (existing.quantityConsumed > existing.quantityBought) {
          throw new Error(
            `Consumption exceeds available stock for ${existing.itemName}. Remaining: ${existing.quantityBought - (existing.quantityConsumed - (u.qtyConsumed || 0))}`
          )
        }
        map.set(key, existing)
      }
      return [...map.values()]
    })
  }

  function handleManualPurchaseSubmit(e) {
    e.preventDefault()
    setError('')
    setInfo('')
    const itemName = purchaseForm.itemName?.trim()
    const quantity = parseNumber(purchaseForm.quantity)
    let gstAmount = parseNumber(purchaseForm.gstAmount)
    const unitPrice = parseNumber(purchaseForm.unitPrice)
    let gstRate = parseNumber(purchaseForm.gstRate)
    const dateStr = normalizeDateString(purchaseForm.date)
    if (!itemName || quantity <= 0) {
      setError('Enter a valid item name and quantity for purchase.')
      return
    }
    try {
      // derive gst rate if not provided but gst amount and unit price are present
      if ((!gstRate || gstRate <= 0) && gstAmount > 0 && unitPrice > 0 && quantity > 0) {
        gstRate = (gstAmount / (unitPrice * quantity)) * 100
      }
      // derive gst amount from unit price and rate when not given
      if ((!gstAmount || gstAmount <= 0) && unitPrice > 0 && gstRate > 0 && quantity > 0) {
        gstAmount = (unitPrice * quantity * gstRate) / 100
      }
      upsertMaster([{ 
        itemName, 
        qtyBought: quantity, 
        gstPaid: gstAmount,
        firstPurchaseDate: dateStr,
        unitPriceNumerator: unitPrice > 0 ? unitPrice * quantity : 0,
        unitPriceDenominator: unitPrice > 0 ? quantity : 0,
        gstRateWeightedNumerator: gstRate > 0 ? gstRate * quantity : 0,
        gstRateWeightedDenominator: gstRate > 0 ? quantity : 0,
      }])
      // log raw purchase row
      setPurchaseLog((prev) => ([
        ...prev,
        {
          date: dateStr,
          itemName,
          itemNumber: '',
          quantity,
          unitPrice,
          gstRate,
          gstAmount,
        },
      ]))
      setPurchaseForm(emptyRow())
      setInfo('Purchase added.')
    } catch (err) {
      setError(err.message)
    }
  }

  function handleManualConsumeSubmit(e) {
    e.preventDefault()
    setError('')
    setInfo('')
    const itemName = consumeForm.itemName?.trim()
    const quantity = parseNumber(consumeForm.quantity)
    let gstAmount = parseNumber(consumeForm.gstAmount)
    const dateStr = normalizeDateString(consumeForm.date)
    const unitPrice = parseNumber(consumeForm.unitPrice)
    let gstRate = parseNumber(consumeForm.gstRate)
    if (!itemName || quantity <= 0) {
      setError('Enter a valid item name and quantity for consumption.')
      return
    }
    const existing = master.find((m) => normalizeName(m.itemName) === normalizeName(itemName))
    const remaining = (existing?.quantityBought || 0) - (existing?.quantityConsumed || 0)
    if (quantity > remaining) {
      setError(`Cannot consume ${quantity}. Available: ${remaining}`)
      return
    }
    try {
      if ((!gstRate || gstRate <= 0) && gstAmount > 0 && unitPrice > 0 && quantity > 0) {
        gstRate = (gstAmount / (unitPrice * quantity)) * 100
      }
      if ((!gstAmount || gstAmount <= 0) && unitPrice > 0 && gstRate > 0 && quantity > 0) {
        gstAmount = (unitPrice * quantity * gstRate) / 100
      }
      upsertMaster([{ 
        itemName, 
        qtyConsumed: quantity, 
        gstUsed: gstAmount,
        consumeDates: dateStr ? [dateStr] : [],
        latestConsumeDate: dateStr || '',
      }])
      // log raw consumption row
      setConsumeLog((prev) => ([
        ...prev,
        {
          date: dateStr,
          itemName,
          quantity,
          unitPrice,
          gstRate,
          gstAmount,
        },
      ]))
      setConsumeForm(emptyRow())
      setInfo('Consumption added.')
    } catch (err) {
      setError(err.message)
    }
  }

  function readExcel(file, type) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader()
      reader.onload = (e) => {
        const data = new Uint8Array(e.target.result)
        const wb = XLSX.read(data, { type: 'array' })
        const ws = wb.Sheets[wb.SheetNames[0]]
        const json = XLSX.utils.sheet_to_json(ws)
        resolve(json)
      }
      reader.onerror = reject
      reader.readAsArrayBuffer(file)
    })
  }

  async function handleUploadPurchase(e) {
    setError('')
    setInfo('')
    const file = e.target.files?.[0]
    if (!file) return
    try {
      const rows = await readExcel(file, 'purchase')
      const mapped = rows.map((r) => ({
        itemName: r['Item Name'] ?? r['item name'] ?? r.itemName,
        quantity: r['Quantity'] ?? r.quantity,
        gstAmount: r['GST Amount'] ?? r['GST Paid'] ?? r.gstAmount,
        unitPrice: r['Unit Price'] ?? r.unitPrice,
        gstRate: r['GST Rate'] ?? r['GST Rate (%)'] ?? r['Gst Rate (%)'] ?? r.gstRate,
        date: r['Date'] ?? r.date,
        itemNumber: r['Item Number'] ?? r['Item No'] ?? r['Item #'] ?? r.itemNumber,
      }))
      const grouped = groupPurchases(mapped)
      // log uploaded purchase rows
      const uploadedPurchaseRows = mapped.map((r) => {
        const unitPriceRaw = r.unitPrice
        const gstRateRaw = r.gstRate
        const gstAmountRaw = r.gstAmount
        return {
          date: normalizeDateString(r.date),
          itemName: r.itemName,
          itemNumber: (r.itemNumber ?? '').toString().trim(),
          quantity: parseNumber(r.quantity),
          unitPrice: unitPriceRaw !== undefined && unitPriceRaw !== null && unitPriceRaw !== '' ? parseNumber(unitPriceRaw) : '',
          gstRate: gstRateRaw !== undefined && gstRateRaw !== null && gstRateRaw !== '' ? parseNumber(gstRateRaw) : '',
          gstAmount: gstAmountRaw !== undefined && gstAmountRaw !== null && gstAmountRaw !== '' ? parseNumber(gstAmountRaw) : '',
        }
      })
      setPurchaseLog((prev) => ([...prev, ...uploadedPurchaseRows]))
      upsertMaster(grouped)
      setInfo(`Imported ${rows.length} purchase rows.`)
    } catch (err) {
      setError(err.message)
    } finally {
      if (fileInputPurchase.current) fileInputPurchase.current.value = ''
    }
  }

  async function handleUploadConsume(e) {
    setError('')
    setInfo('')
    const file = e.target.files?.[0]
    if (!file) return
    try {
      const rows = await readExcel(file, 'consume')
      const mapped = rows.map((r) => ({
        itemName: r['Item Name'] ?? r.itemName,
        quantity: r['Quantity'] ?? r.quantity,
        unitPrice: r['Unit Price'] ?? r.unitPrice,
        gstRate: r['GST Rate'] ?? r['GST Rate (%)'] ?? r['Gst Rate (%)'] ?? r.gstRate,
        gstAmount: r['GST Amount'] ?? r['GST Used'] ?? r.gstAmount,
        date: r['Date'] ?? r.date,
      }))
      const grouped = groupConsumption(mapped)

      // validate consumption against available stock before applying
      const map = new Map(master.map((m) => [normalizeName(m.itemName), m]))
      for (const g of grouped) {
        const m = map.get(normalizeName(g.itemName))
        const remaining = (m?.quantityBought || 0) - (m?.quantityConsumed || 0)
        if (g.qtyConsumed > remaining) {
          throw new Error(
            `Consumption of ${g.qtyConsumed} for ${g.itemName} exceeds available ${remaining}.`
          )
        }
      }

      // log uploaded consumption rows
      const uploadedConsumeRows = mapped.map((r) => {
        const unitPriceRaw = r.unitPrice
        const gstRateRaw = r.gstRate
        const gstAmountRaw = r.gstAmount
        return {
          date: normalizeDateString(r.date),
          itemName: r.itemName,
          quantity: parseNumber(r.quantity),
          unitPrice: unitPriceRaw !== undefined && unitPriceRaw !== null && unitPriceRaw !== '' ? parseNumber(unitPriceRaw) : '',
          gstRate: gstRateRaw !== undefined && gstRateRaw !== null && gstRateRaw !== '' ? parseNumber(gstRateRaw) : '',
          gstAmount: gstAmountRaw !== undefined && gstAmountRaw !== null && gstAmountRaw !== '' ? parseNumber(gstAmountRaw) : '',
        }
      })
      setConsumeLog((prev) => ([...prev, ...uploadedConsumeRows]))
      upsertMaster(grouped)
      setInfo(`Imported ${rows.length} consumption rows.`)
    } catch (err) {
      setError(err.message)
    } finally {
      if (fileInputConsume.current) fileInputConsume.current.value = ''
    }
  }

  function handleClearSaved() {
    try {
      localStorage.removeItem('gstm_master_v1')
    } catch (e) {
      // ignore
    }
    setMaster([])
    setInfo('Cleared saved data.')
  }

  function buildSummaryRows() {
    return calculatedMaster.map((m, idx) => ({
      'Item Number': m.itemNumber ? (Number(m.itemNumber) || (idx + 1)) : (idx + 1),
      'Item Name': m.itemName,
      'Purchase Date (Earliest)': m.firstPurchaseDate || '',
      'Total Purchase Quantity': m.quantityBought || 0,
      'Consume Date(s)': (m.consumeDates || []).sort().join(', ') || m.latestConsumeDate || '',
      'Total Quantity Consumed': m.quantityConsumed || 0,
      'Total Quantity Left': m.quantityRemaining || 0,
      'Total GST Paid': m.gstPaid || 0,
      'Total GST Consumed': m.gstUsed || 0,
      'Total GST Left': m.remainingGst || 0,
      'Per Unit Price': m.avgUnitPrice || 0,
      'GST Rate (%)': m.avgGstRate || 0,
      'Item Value (₹)': m.totalValue || 0,
      'Status': m.status,
    }))
  }

  function downloadMaster() {
    // 1) Purchases sheet from purchaseLog
    const purchasesHeaders = ['Item No.', 'Date', 'Item Name', 'Quantity', 'Unit Price', 'GST Rate (%)', 'GST Amount']
    const purchasesData = [purchasesHeaders]
    purchaseLog.forEach((r, idx) => {
      const rawNo = (r.itemNumber ?? '').toString().trim()
      let itemNo = Number(rawNo)
      if (!Number.isFinite(itemNo) || itemNo <= 0) itemNo = idx + 1
      purchasesData.push([
        itemNo,
        r.date || '',
        r.itemName || '',
        r.quantity === '' ? '' : (r.quantity || 0),
        r.unitPrice === '' ? '' : (r.unitPrice || 0),
        r.gstRate === '' ? '' : (r.gstRate || 0),
        r.gstAmount === '' ? '' : (r.gstAmount || 0),
      ])
    })
    const wsPurchases = XLSX.utils.aoa_to_sheet(purchasesData)

    // 2) Consumption sheet from consumeLog
    const consumeHeaders = ['Item No.', 'Date', 'Item Name', 'Quantity', 'Unit Price', 'GST Rate (%)', 'GST Amount']
    const consumeData = [consumeHeaders]
    consumeLog.forEach((r, idx) => {
      const itemNo = idx + 1
      consumeData.push([
        itemNo,
        r.date || '',
        r.itemName || '',
        r.quantity === '' ? '' : (r.quantity || 0),
        r.unitPrice === '' ? '' : (r.unitPrice || 0),
        r.gstRate === '' ? '' : (r.gstRate || 0),
        r.gstAmount === '' ? '' : (r.gstAmount || 0),
      ])
    })
    const wsConsume = XLSX.utils.aoa_to_sheet(consumeData)

    // 3) Summary sheet (existing)
    const rows = buildSummaryRows()
    const headers = [
      { key: 'Item Number', label: 'Item\nNo.' },
      { key: 'Item Name', label: 'Item\nName' },
      { key: 'Purchase Date (Earliest)', label: 'Purchase\nDate\n(Earliest)' },
      { key: 'Total Purchase Quantity', label: 'Total\nPurchase\nQuantity' },
      { key: 'Consume Date(s)', label: 'Consume\nDate(s)' },
      { key: 'Total Quantity Consumed', label: 'Total\nQuantity\nConsumed' },
      { key: 'Total Quantity Left', label: 'Total\nQuantity\nLeft' },
      { key: 'Total GST Paid', label: 'Total\nGST\nPaid' },
      { key: 'Total GST Consumed', label: 'Total\nGST\nConsumed' },
      { key: 'Total GST Left', label: 'Total\nGST\nLeft' },
      { key: 'Per Unit Price', label: 'Per\nUnit\nPrice' },
      { key: 'GST Rate (%)', label: 'GST\nRate\n(%)' },
      { key: 'Item Value (₹)', label: 'Item\nValue\n(₹)' },
      { key: 'Status', label: 'Status' },
    ]
    const summaryAoA = [headers.map((h) => h.label)]
    for (const r of rows) summaryAoA.push(headers.map((h) => r[h.key]))
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryAoA)

    // Styles
    const headerStyle = {
      font: { bold: true },
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
      border: {
        top: { style: 'thin', color: { rgb: '263055' } },
        left: { style: 'thin', color: { rgb: '263055' } },
        right: { style: 'thin', color: { rgb: '263055' } },
        bottom: { style: 'thin', color: { rgb: '263055' } },
      },
    }
    const cellStyle = {
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
      border: {
        top: { style: 'thin', color: { rgb: 'E6E6E6' } },
        left: { style: 'thin', color: { rgb: 'E6E6E6' } },
        right: { style: 'thin', color: { rgb: 'E6E6E6' } },
        bottom: { style: 'thin', color: { rgb: 'E6E6E6' } },
      },
    }
    function styleSheet(ws, cols = []) {
      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1:A1')
      for (let C = range.s.c; C <= range.e.c; C++) {
        const addr = XLSX.utils.encode_cell({ r: 0, c: C })
        if (!ws[addr]) continue
        ws[addr].s = headerStyle
      }
      for (let R = 1; R <= range.e.r; R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
          const addr = XLSX.utils.encode_cell({ r: R, c: C })
          if (!ws[addr]) continue
          ws[addr].s = cellStyle
        }
      }
      ws['!cols'] = cols
      ws['!rows'] = [{ hpt: 45 }]
      return range
    }

    // Style Purchases
    const rangePurch = styleSheet(wsPurchases, [
      { wch: 10 }, // Item No.
      { wch: 12 }, // Date
      { wch: 22 }, // Item Name
      { wch: 10 }, // Quantity
      { wch: 14 }, // Unit Price
      { wch: 12 }, // GST Rate
      { wch: 14 }, // GST Amount
    ])
    const pItemIdx = 0, pQtyIdx = 3, pUnitIdx = 4, pRateIdx = 5, pAmtIdx = 6
    for (let R = 1; R <= rangePurch.e.r; R++) {
      const ino = XLSX.utils.encode_cell({ r: R, c: pItemIdx })
      const q = XLSX.utils.encode_cell({ r: R, c: pQtyIdx })
      const u = XLSX.utils.encode_cell({ r: R, c: pUnitIdx })
      const gr = XLSX.utils.encode_cell({ r: R, c: pRateIdx })
      const ga = XLSX.utils.encode_cell({ r: R, c: pAmtIdx })
      if (wsPurchases[ino]) wsPurchases[ino].z = '0'
      if (wsPurchases[q]) wsPurchases[q].z = '0'
      if (wsPurchases[u]) wsPurchases[u].z = '₹ #,##0.00'
      if (wsPurchases[gr]) wsPurchases[gr].z = '0.00'
      if (wsPurchases[ga]) wsPurchases[ga].z = '₹ #,##0.00'
    }

    // Style Consumption
    const rangeCons = styleSheet(wsConsume, [
      { wch: 10 }, // Item No.
      { wch: 12 }, // Date
      { wch: 22 }, // Item Name
      { wch: 10 }, // Quantity
      { wch: 14 }, // Unit Price
      { wch: 12 }, // GST Rate
      { wch: 14 }, // GST Amount
    ])
    const cItemIdx = 0, cQtyIdx = 3, cUnitIdx = 4, cRateIdx = 5, cAmtIdx = 6
    for (let R = 1; R <= rangeCons.e.r; R++) {
      const ino = XLSX.utils.encode_cell({ r: R, c: cItemIdx })
      const q = XLSX.utils.encode_cell({ r: R, c: cQtyIdx })
      const u = XLSX.utils.encode_cell({ r: R, c: cUnitIdx })
      const gr = XLSX.utils.encode_cell({ r: R, c: cRateIdx })
      const ga = XLSX.utils.encode_cell({ r: R, c: cAmtIdx })
      if (wsConsume[ino]) wsConsume[ino].z = '0'
      if (wsConsume[q]) wsConsume[q].z = '0'
      if (wsConsume[u]) wsConsume[u].z = '₹ #,##0.00'
      if (wsConsume[gr]) wsConsume[gr].z = '0.00'
      if (wsConsume[ga]) wsConsume[ga].z = '₹ #,##0.00'
    }

    // Style Summary (existing)
    const rangeSum = styleSheet(wsSummary, [
      { wch: 10 }, { wch: 16 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 10 },
    ])
    const perUnitIdx = headers.findIndex((h) => h.key === 'Per Unit Price')
    const itemNoIdx = headers.findIndex((h) => h.key === 'Item Number')
    const gstRateIdx = headers.findIndex((h) => h.key === 'GST Rate (%)')
    const valueIdx = headers.findIndex((h) => h.key === 'Item Value (₹)')
    const qtyLeftIdx = headers.findIndex((h) => h.key === 'Total Quantity Left')
    const qtyBuyIdx = headers.findIndex((h) => h.key === 'Total Purchase Quantity')
    const qtyConsIdx = headers.findIndex((h) => h.key === 'Total Quantity Consumed')
    for (let R = 1; R <= rangeSum.e.r; R++) {
      const inAddr = XLSX.utils.encode_cell({ r: R, c: itemNoIdx })
      const puAddr = XLSX.utils.encode_cell({ r: R, c: perUnitIdx })
      const grAddr = XLSX.utils.encode_cell({ r: R, c: gstRateIdx })
      const valAddr = XLSX.utils.encode_cell({ r: R, c: valueIdx })
      const qlAddr = XLSX.utils.encode_cell({ r: R, c: qtyLeftIdx })
      const qbAddr = XLSX.utils.encode_cell({ r: R, c: qtyBuyIdx })
      const qcAddr = XLSX.utils.encode_cell({ r: R, c: qtyConsIdx })
      if (wsSummary[inAddr]) wsSummary[inAddr].z = '0'
      if (wsSummary[puAddr]) wsSummary[puAddr].z = '₹ #,##0.00'
      if (wsSummary[grAddr]) wsSummary[grAddr].z = '0.00'
      if (wsSummary[valAddr]) wsSummary[valAddr].z = '₹ #,##0.00'
      if (wsSummary[qlAddr]) wsSummary[qlAddr].z = '0'
      if (wsSummary[qbAddr]) wsSummary[qbAddr].z = '0'
      if (wsSummary[qcAddr]) wsSummary[qcAddr].z = '0'
    }

    // Build workbook with three sheets
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, wsPurchases, 'Purchases')
    XLSX.utils.book_append_sheet(wb, wsConsume, 'Consumption')
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Summary')
    const filename = `inventory_summary_${new Date().toISOString().replace(/[:]/g, '-')}.xlsx`
    // Write workbook to Blob to save into IndexedDB
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    const fileBlob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })

    // Save into IndexedDB history
    const id = crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}_${Math.random().toString(36).slice(2)}`
    const record = {
      id,
      title: 'Inventory Summary',
      timestamp: Date.now(),
      metadata: {
        itemCount: calculatedMaster.length,
        purchaseRows: purchaseLog.length,
        consumeRows: consumeLog.length,
      },
      fileBlob,
    }
    idbAddSummary(record).then(() => {
      setHistory((prev) => [{ id: record.id, title: record.title, timestamp: record.timestamp, metadata: record.metadata }, ...prev])
    }).catch(() => {
      // ignore persist errors for UX
    })

    // Also save to disk via File System Access API if enabled and supported
    ;(async () => {
      if (!autoSaveSupported) return
      try {
        let handle = folderHandle
        if (!autoSaveEnabled || !handle) return
        // check permission
        let perm = await handle.queryPermission({ mode: 'readwrite' })
        if (perm !== 'granted') {
          perm = await handle.requestPermission({ mode: 'readwrite' })
        }
        if (perm !== 'granted') return
        const fileHandle = await handle.getFileHandle(filename, { create: true })
        const writable = await fileHandle.createWritable()
        await writable.write(fileBlob)
        await writable.close()
      } catch (e) {
        // if failed due to permission or invalid handle, silently ignore
      }
    })()

    // Trigger download for the user
    XLSX.writeFile(wb, filename)
  }

  return (
    <div className="container">
      <h2>GSTM Inventory (No DB)</h2>
      <p className="caps">Upload purchase/consumption Excel or add rows manually.</p>

      {error && <div className="card error">{error}</div>}
      {info && <div className="card good">{info}</div>}

      <div className="card">
        <h3>Upload</h3>
        <div className="row">
          <div>
            <div className="caps">Purchase Excel</div>
            <input ref={fileInputPurchase} type="file" accept=".xlsx,.xls" onChange={handleUploadPurchase} />
          </div>
          <div>
            <div className="caps">Consumption Excel</div>
            <input ref={fileInputConsume} type="file" accept=".xlsx,.xls" onChange={handleUploadConsume} />
          </div>
          <div className="spacer" />
          <button onClick={downloadMaster}>Download Summary Excel</button>
          {autoSaveSupported && (
            <button className="btn-sm" onClick={async () => {
              try {
                const handle = await window.showDirectoryPicker()
                const perm = await handle.requestPermission({ mode: 'readwrite' })
                if (perm === 'granted') {
                  await idbSaveFolderHandle(handle)
                  setFolderHandle(handle)
                  setAutoSaveEnabled(true)
                  setFolderPath(handle.name || 'Selected Folder')
                }
              } catch {}
            }}>{autoSaveEnabled ? 'Change Auto-Save Folder' : 'Enable Auto-Save'}</button>
          )}
          <button className="bad" onClick={handleClearSaved}>Clear Saved Data</button>
        </div>
      </div>


      

      <div className="row">
        <div className="card" style={{ flex: 1 }}>
          <h3>Manual Purchase</h3>
          <form className="row" onSubmit={handleManualPurchaseSubmit}>
            <input required placeholder="Date" type="date" value={purchaseForm.date} onChange={(e) => setPurchaseForm((s) => ({ ...s, date: e.target.value }))} />
            <input required placeholder="Item Name" value={purchaseForm.itemName} onChange={(e) => setPurchaseForm((s) => ({ ...s, itemName: e.target.value }))} />
            <input required placeholder="Quantity" min="0" step="1" type="number" value={purchaseForm.quantity} onChange={(e) => setPurchaseForm((s) => ({ ...s, quantity: e.target.value }))} />
            <input required placeholder="Unit Price" min="0" step="0.01" type="number" value={purchaseForm.unitPrice} onChange={(e) => setPurchaseForm((s) => ({ ...s, unitPrice: e.target.value }))} />
            <input required placeholder="GST Rate (%)" min="0" step="0.01" type="number" value={purchaseForm.gstRate} onChange={(e) => setPurchaseForm((s) => ({ ...s, gstRate: e.target.value }))} />
            <input placeholder="GST Amount (optional)" min="0" step="0.01" type="number" value={purchaseForm.gstAmount} onChange={(e) => setPurchaseForm((s) => ({ ...s, gstAmount: e.target.value }))} />
            <button type="submit">Add</button>
          </form>
        </div>
        <div className="card" style={{ flex: 1 }}>
          <h3>Manual Consumption</h3>
          <form className="row" onSubmit={handleManualConsumeSubmit}>
            <input required placeholder="Date" type="date" value={consumeForm.date} onChange={(e) => setConsumeForm((s) => ({ ...s, date: e.target.value }))} />
            <input required placeholder="Item Name" value={consumeForm.itemName} onChange={(e) => setConsumeForm((s) => ({ ...s, itemName: e.target.value }))} />
            <input required placeholder="Quantity Consumed" min="0" step="1" type="number" value={consumeForm.quantity} onChange={(e) => setConsumeForm((s) => ({ ...s, quantity: e.target.value }))} />
            <input required placeholder="Unit Price" min="0" step="0.01" type="number" value={consumeForm.unitPrice} onChange={(e) => setConsumeForm((s) => ({ ...s, unitPrice: e.target.value }))} />
            <input required placeholder="GST Rate (%)" min="0" step="0.01" type="number" value={consumeForm.gstRate} onChange={(e) => setConsumeForm((s) => ({ ...s, gstRate: e.target.value }))} />
            <input placeholder="GST Amount (optional)" min="0" step="0.01" type="number" value={consumeForm.gstAmount} onChange={(e) => setConsumeForm((s) => ({ ...s, gstAmount: e.target.value }))} />
            <button type="submit" className="bad">Consume</button>
          </form>
        </div>
      </div>

      <div className="card">
        <h3>Summary Preview</h3>
        <table>
          <thead>
            <tr>
              <th>Item No.</th>
              <th>Item Name</th>
              <th>Purchase Date</th>
              <th>Total Purchase Qty</th>
              <th>Consume Dates</th>
              <th>Total Consumed</th>
              <th>Qty Left</th>
              <th>GST Paid</th>
              <th>GST Consumed</th>
              <th>GST Left</th>
              <th>Per Unit Price</th>
              <th>GST Rate (%)</th>
              <th>₹ Value</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody>
            {calculatedMaster.length > 0 && buildSummaryRows().map((row) => (
              <tr key={normalizeName(row['Item Name'])}>
                <td>{row['Item Number']}</td>
                <td>{row['Item Name']}</td>
                <td>{row['Purchase Date (Earliest)']}</td>
                <td>{row['Total Purchase Quantity']}</td>
                <td>{row['Consume Date(s)']}</td>
                <td>{row['Total Quantity Consumed']}</td>
                <td>{row['Total Quantity Left']}</td>
                <td>{row['Total GST Paid']}</td>
                <td>{row['Total GST Consumed']}</td>
                <td>{row['Total GST Left']}</td>
                <td>₹ {Number(row['Per Unit Price'] || 0).toFixed(2)}</td>
                <td>{Number(row['GST Rate (%)'] || 0).toFixed(2)}</td>
                <td>₹ {Number(row['Item Value (₹)'] || 0).toFixed(2)}</td>
                <td style={{color: row['Status']==='Low Stock' ? '#ff4d4f' : '#2ecc71'}}>{row['Status']}</td>
              </tr>
            ))}
            {calculatedMaster.length === 0 && (
              <tr>
                <td colSpan={10} style={{ textAlign: 'center', color: '#8ea2c9' }}>
                  No items yet. Upload Excel or add manually.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      <div className="card">
        <div className="row" style={{ alignItems: 'center' }}>
          <h3 style={{ margin: 0 }}>History</h3>
          <div className="spacer" />
          <div className="row" style={{ gap: 8 }}>
            {history.length > 0 && (
              <button className="bad" onClick={async () => {
                try {
                  await idbClearAll()
                  setHistory([])
                } catch {}
              }}>Clear All History</button>
            )}
            <button onClick={() => setShowHistory((v) => !v)}>{showHistory ? 'Hide' : 'Show'} ({history.length})</button>
          </div>
        </div>

        {showHistory && (
          <>
            {historyLoading && <div className="caps">Loading history…</div>}
            {historyError && <div className="card error">{historyError}</div>}
            {!historyLoading && history.length === 0 && (
              <div className="caps" style={{ color: '#8ea2c9' }}>No saved reports yet.</div>
            )}
            {!historyLoading && history.length > 0 && (
              <>
                <div style={{ maxHeight: 320, overflowY: 'auto', marginTop: 8 }}>
                  <table>
                    <thead>
                      <tr>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Title</th>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Date</th>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Items</th>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Purchases</th>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Consumption</th>
                        <th style={{ position: 'sticky', top: 0, background: 'rgb(24,31,54)' }}>Actions</th>
                      </tr>
                    </thead>
                    <tbody>
                      {history.slice(0, historyLimit).map((h) => (
                        <tr key={h.id}>
                          <td>{h.title || 'Summary'}</td>
                          <td>{new Date(h.timestamp).toLocaleString()}</td>
                          <td>{h.metadata?.itemCount ?? '-'}</td>
                          <td>{h.metadata?.purchaseRows ?? '-'}</td>
                          <td>{h.metadata?.consumeRows ?? '-'}</td>
                          <td>
                            <button onClick={async () => {
                              try {
                                const rec = await idbGetSummary(h.id)
                                if (!rec?.fileBlob) return
                                const url = URL.createObjectURL(rec.fileBlob)
                                const a = document.createElement('a')
                                a.href = url
                                a.download = `inventory_summary_${new Date(rec.timestamp).toISOString().replace(/[:]/g, '-')}.xlsx`
                                document.body.appendChild(a)
                                a.click()
                                a.remove()
                                URL.revokeObjectURL(url)
                              } catch {}
                            }}>Download</button>
                            <button className="bad" onClick={async () => {
                              try {
                                await idbDeleteSummary(h.id)
                                setHistory((prev) => prev.filter((x) => x.id !== h.id))
                              } catch {}
                            }}>Delete</button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="row" style={{ gap: 8, marginTop: 8 }}>
                  {historyLimit < history.length && (
                    <>
                      <button onClick={() => setHistoryLimit((n) => Math.min(n + 10, history.length))}>Show More</button>
                      <button onClick={() => setHistoryLimit(history.length)}>Show All</button>
                    </>
                  )}
                  {history.length > 5 && historyLimit > 5 && (
                    <button onClick={() => setHistoryLimit(5)}>Collapse</button>
                  )}
                </div>
              </>
            )}
          </>
        )}
      </div>
    </div>
  )
}

export default App


