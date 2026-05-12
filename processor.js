// ============ STATUS MAPPING ============
export const BOSTA_STATUS_MAP = {
  'Delivered': 'مكتمل',
  'Returned to origin': 'مرتجع',
  'Returned': 'مرتجع',
  'Return Requested': 'مرتجع',
  'Out for return': 'مرتجع',
  'Cancelled': 'ملغي',
  'In transit between hubs': 'جاري التوصيل',
  'In Transit': 'جاري التوصيل',
  'Received at warehouse': 'جاري التوصيل',
  'Received at warehouse-On Hold': 'جاري التوصيل',
  'Ready to Dispatch': 'جاري التوصيل',
  'Out for delivery': 'جاري التوصيل',
  'Out for Delivery': 'جاري التوصيل',
  'Exception': 'جاري التوصيل',
  'Created': 'جاري التوصيل',
}

// Website accepts only these 5 statuses
export const VALID_STATUSES = ['جاري التوصيل', 'قيد المراجعة', 'مرتجع', 'مكتمل', 'ملغي']

// CC status → website status
export const CC_TO_WEBSITE = {
  'جاري التوصيل': 'جاري التوصيل',
  'مكتمل': 'مكتمل',
  'ملغي': 'ملغي',
  'مرتجع': 'مرتجع',
  'واتساب': 'قيد المراجعة',
  'لم يرد': 'قيد المراجعة',
  'قيد المراجعة': 'قيد المراجعة',
}

export const CITY_MAP = {
  'C': 'القاهرة', 'GH': 'الجيزة', 'GZ': 'الجيزة',
  'ALX': 'الإسكندرية', 'KB': 'كفر الشيخ', 'KFS': 'كفر الشيخ',
  'KN': 'قنا', 'BNS': 'بني سويف', 'BH': 'البحيرة', 'BA': 'البحيرة',
  'MN': 'المنيا', 'MT': 'المنيا', 'B': 'بني سويف',
  'SHG': 'سوهاج', 'AST': 'أسيوط', 'ASN': 'أسوان',
  'DK': 'الدقهلية', 'SHR': 'الشرقية', 'MNF': 'المنوفية',
  'FYM': 'الفيوم', 'IS': 'الإسماعيلية', 'PTS': 'بورسعيد',
  'SU': 'السويس', 'SUZ': 'السويس', 'DT': 'دمياط',
  'LX': 'الأقصر', 'WAD': 'الوادي الجديد',
  'HU': 'حلوان', 'SIN': 'شمال سيناء', 'JS': 'جنوب سيناء',
  'Madinty': 'مدينتي',
}

// ============ HELPERS ============
export function normalizeStatus(status, mappingDict) {
  if (!status) return ''
  const s = String(status).trim()
  return mappingDict[s] || s
}

export function extractName(addr) {
  if (!addr) return ''
  return String(addr).split('||')[0].trim()
}

export function extractCity(addr) {
  if (!addr) return ''
  const parts = String(addr).split('||').map(p => p.trim())
  if (parts.length >= 4) {
    let city = parts[parts.length - 2]
    if (city === 'EG') city = parts[parts.length - 3]
    return CITY_MAP[city] || city
  }
  return ''
}

export function extractStreet(addr) {
  if (!addr) return ''
  const parts = String(addr).split('||')
  return parts.length >= 2 ? parts[1].trim() : ''
}

export function parseProductQty(productStr) {
  if (!productStr) return ['', 1]
  const items = String(productStr).split(',')
  const match = items[0].trim().match(/(.+?)\s*\|\s*[الكمية]+\s*(\d+)/)
  if (match) return [match[1].trim(), parseInt(match[2])]
  return [items[0].trim(), 1]
}

export function normPhone(p) {
  p = String(p || '').trim().replace(/[\s+\-]/g, '')
  if (p.startsWith('20')) p = '0' + p.slice(2)
  if (!p.startsWith('0') && p.length === 10) p = '0' + p
  return p
}

export function today() {
  const d = new Date()
  return `${d.getFullYear()}_${String(d.getMonth()+1).padStart(2,'0')}_${String(d.getDate()).padStart(2,'0')}`
}

// ============ MAIN PROCESSOR ============
export function processOrders({ websiteData, ccData, bostaData, mappingDict }) {
  // Deep clone
  let orders = JSON.parse(JSON.stringify(websiteData))

  // Build Bosta lookup: orderId → { status, timestamp }
  const bostaLookup = {}
  if (bostaData) {
    bostaData.forEach(row => {
      const oid = String(row['Business Reference Number'] || '').trim()
      const rawStatus = String(row['Delivery State'] || '').trim()
      const status = BOSTA_STATUS_MAP[rawStatus] || ''
      const ts = row['Updated at'] || row['Delivered at'] || ''
      if (oid && status) bostaLookup[oid] = { status, ts }
    })
  }

  // Build CC lookup: orderId → { status, timestamp }
  const ccLookup = {}
  if (ccData) {
    // Handle multi-sheet (array of arrays or flat)
    const rows = Array.isArray(ccData[0]) ? ccData.flat() : ccData
    rows.forEach(row => {
      const oid = String(row['رقم الطلب'] || '').trim()
      if (!oid) return
      const rawStatus = normalizeStatus(row['حالة الطلب'], mappingDict)
      const webStatus = CC_TO_WEBSITE[rawStatus] || null
      const ts = row['تاريخ الطلب'] || ''
      if (oid && webStatus) ccLookup[oid] = { status: webStatus, ts }
    })
  }

  // Process each order
  const changedOrders = []
  const processedOrders = orders.map(order => {
    const oid = String(order['رقم الطلب'] || '').trim()
    const originalStatus = order['حالة الطلب']
    let newStatus = originalStatus

    // Apply CC
    if (ccLookup[oid]) newStatus = ccLookup[oid].status

    // Apply Bosta (conflict resolution: latest timestamp wins)
    if (bostaLookup[oid]) {
      if (ccLookup[oid] && bostaLookup[oid].ts && ccLookup[oid].ts) {
        const bostaTime = new Date(bostaLookup[oid].ts)
        const ccTime = new Date(ccLookup[oid].ts)
        newStatus = bostaTime >= ccTime ? bostaLookup[oid].status : newStatus
      } else {
        newStatus = bostaLookup[oid].status
      }
    }

    // Only use valid statuses
    if (!VALID_STATUSES.includes(newStatus)) newStatus = originalStatus

    if (newStatus !== originalStatus) {
      changedOrders.push({ ...order, 'حالة الطلب': newStatus })
    }

    return { ...order, 'حالة الطلب': newStatus }
  })

  // Output 1: Call Center - pending orders
  const ccOutput = processedOrders.filter(r => r['حالة الطلب'] === 'قيد المراجعة')

  // Output 2: Bosta - delivering orders
  const deliveringOrders = processedOrders.filter(r => r['حالة الطلب'] === 'جاري التوصيل')
  const bostaOutput = buildBostaRows(deliveringOrders)

  // Output 3: Website sync (delta only)
  const syncOutput = changedOrders

  // Stats
  const stats = {}
  VALID_STATUSES.forEach(s => {
    stats[s] = processedOrders.filter(r => r['حالة الطلب'] === s).length
  })
  stats['total'] = processedOrders.length
  stats['changed'] = changedOrders.length

  return { ccOutput, bostaOutput, syncOutput, stats, processedOrders }
}

export function buildBostaRows(orders) {
  return orders.map(row => {
    const [product, qty] = parseProductQty(row['المنتجات'])
    return {
      col1_name: extractName(row['العنوان']),
      col2_phone: normPhone(row['رقم العميل'] || ''),
      col3_phone2: '',
      col4_city: extractCity(row['العنوان']),
      col5_area: '',
      col6_address: extractStreet(row['العنوان']),
      col7_landmark: '',
      col8_work: '',
      col9_link: '',
      col10_notes: '',
      col12_cash: isNaN(row['الاجمالي']) ? 0 : parseInt(row['الاجمالي'] || 0),
      col13_qty: qty,
      col14_desc: product,
      col15_ref: String(row['رقم الطلب'] || '').trim(),
    }
  })
}
