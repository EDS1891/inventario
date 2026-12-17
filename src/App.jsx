import { useState, useEffect, useCallback, useRef, Fragment } from 'react'
import { supabase } from './supabase.js'
import ExcelJS from 'exceljs'

const TALLE_ORDER = ['2','4','6','8','10','12','14','Único','S','M','L','XL','XXL','XXXL']
const TALLES_ADULTO = ['S','M','L','XL','XXL','XXXL','Único']
const TALLES_NINO   = ['2','4','6','8','10','12','14']
const RECEPTORES = ['1° División','3° División','Juveniles','Captación','Femenino','Juveniles Femenino','Basket','Deportes Anexos','Funcionarios','Marketing','Protocolo','Sponsors','Canjes','Reposición Camisetas']
const DISCIPLINAS_DEPORTES_ANEXOS = ['Atletismo','Bowling','Esports','Fisicoculturismo','Fútbol Inclusivo','Fútbol Playa Masculino','Fútbol Playa Femenino','Fútbol Sala Masculino','Fútbol Sala Femenino','Handball','Volley','Teqball','Cricket','Footgolf','Ciclismo','Paracaidismo','Maxi Basket','Automovilismo','Motociclismo','Hockey Patín','Esgrima']
const PRECIO_CAMISETA = 1945
const PRECIO_SHORT = 1145
const CATEGORIAS = ['Entrenamiento','Juego','Casual']
const OCUPACIONES = ['1° División','3° División','Juveniles','Juveniles Femenino','Captacion']
const DIVISIONES            = ['Sub 19','Sub 17','Sub 16','Sub 15','Sub 14']
const DIVISIONES_FEM        = ['Sub 19','Sub 16','Sub 14']
const CARGOS_REG = ['Administración Palacio','Atención al Socio','Coordinación','Director Técnico','Ayudante Técnico','Videoanalista','Preparador Físico','Entrenador de Arqueros','Doctor/a','Kinesiólogo/a','Nutricionista','Utilero','Utilería 1° División']
const CARGOS_SIN_SECTOR = ['Administración Palacio','Atención al Socio','Utilería 1° División']
const ESTANTES = [...Array.from({length:28},(_,i)=>String(i+1)),'TRANSITO','OFICINA','BAUL 1','BAUL 2','OFICINA UTILERÍA']
const SIN_ALTURA = ['TRANSITO','OFICINA','BAUL 1','BAUL 2','OFICINA UTILERÍA']
const ALTURAS = ['A','B','C','D','E','O']
const UT_ESTANTES = Array.from({length:28},(_,i)=>String(i+1))
const UT_ALTURAS = ['A','B','C','D','E']
const CAMISETA_TIPOS = ['Titular','Alternativa','3°']
const SHORT_TIPOS = ['Titular','Alternativa']
const REP_TIPOS_JUGADOR = ['TRADICIONAL','AMARILLA','VERDE']
const REP_TIPOS_GOLERO  = ['NEGRO','NARANJA','CREMA']
const getRepTipos = (posicion) => posicion === 'Golero' ? REP_TIPOS_GOLERO : REP_TIPOS_JUGADOR
const ROLE_LABELS = { admin:'Admin', 'admin-palacio':'Admin. Palacio', 'solo-vista':'Solo Vista', receptor:'Receptor', receptor_reposiciones:'Receptor + Repos.' }
const ROLE_OPTIONS = [['admin','Administrador'],['admin-palacio','Admin. Palacio'],['solo-vista','Solo Vista'],['receptor','Receptor'],['receptor_reposiciones','Receptor + Reposiciones']]
const PRECIO_DESC_CAMISETA = 1945
const PRECIO_DESC_SHORT = 1145
// helpers: returns # of units with discount (handles old boolean + new numeric format)
const getDescCam = j => { const d = j.descuentoCamiseta, c = Number(j.cantCamiseta)||0; return d===true||d===null||d===undefined ? c : d===false ? 0 : Math.min(Number(d)||0, c) }
const getDescSht = j => { const d = j.descuentoShort, c = Number(j.cantShort)||0; return d===true||d===null||d===undefined ? c : d===false ? 0 : Math.min(Number(d)||0, c) }
const EXTRAS_PRENDAS = [
  {nombre:'Campera Concentración',precio:2245},
  {nombre:'Pantalón Concentración',precio:1660},
  {nombre:'Remera Concentración',precio:1210},
  {nombre:'Remera Entrenamiento',precio:1166},
  {nombre:'Buzo Entrenamiento',precio:1660},
  {nombre:'Campera de Lluvia',precio:2470},
  {nombre:'Short Entrenamiento',precio:1145},
  {nombre:'Pantalón Entrenamiento',precio:1660},
  {nombre:'Calza Corta',precio:1210},
  {nombre:'Calza Larga',precio:1810},
  {nombre:'Remera Térmica Manga Corta',precio:1120},
  {nombre:'Remera Térmica Manga Larga',precio:1320},
  {nombre:'Gorro Lana',precio:820},
  {nombre:'Gorro Visera',precio:820},
  {nombre:'Camiseta',precio:1945},
  {nombre:'Camiseta niño',precio:1570},
]

const DEFAULT_USERS = [
  { username:'compras', role:'admin', displayName:'Compras Peñarol', status:'aprobado' },
  { username:'edominguez@capenarol.com.uy', role:'admin', displayName:'Emiliano Dominguez', status:'aprobado' },
  { username:'iabella@capenarol.com.uy', role:'receptor', displayName:'Ignacio Abella Goday', status:'aprobado' },
  { username:'jfalero@capenarol.com.uy', role:'receptor', displayName:'Joaquín Falero', status:'aprobado' },
  { username:'rferrari@capenarol.com.uy', role:'receptor', displayName:'Rodrigo Ferrari', status:'aprobado' },
  { username:'clauria@capenarol.com.uy', role:'receptor', displayName:'Camilo Lauria', status:'aprobado' },
]
const EMPTY_DB = { articles:[], deliveries:[], movimientos:[], nextId:1, nextDel:1, nextMov:1, nextRep:1, users: DEFAULT_USERS, camisetasUtileria:[], reposiciones:[], plantel:[], repoAlertas:[], descExtras:[] }
const COMPETICIONES = ['CAMPEONATO URUGUAYO','CONMEBOL','COPA LIBERTADORES FEMENINA','COPA LIBERTADORES FÚTBOL SALA','COPA INTERCONTINENTAL SUB 20']
const MODELOS_JUGADOR = ['TRADICIONAL','GRIS','AMARILLA','DORADA','NEGRA Y DORADA','NEGRA Y AMARILLA','AMARILLA FLÚO']
const MODELOS_GOLERO  = ['VERDE','NARANJA','NEGRO','GRIS','ROSADO','CREMA','AMARILLO FLÚO','AMARILLO']

const USERS_KEY = 'dep_usuarios_v1'
const SESSION_KEY = 'dep_session'

// Tracks the timestamp of the data version we have loaded/saved, to detect external changes
let ownSaveTimestamp = 0
// When a conflict is detected, saves are blocked until the user explicitly syncs
let savesBlocked = false
// Prevents auto-save from running concurrently with a manual save
let manualSaveInProgress = false
// Circuit breaker: pause auto-saves after consecutive failures to avoid hammering Supabase
let cbFailures = 0
let cbOpenUntil = 0
// Roles que pueden guardar. La base aplica la misma regla (seguridad_2_cerrar.sql)
const ROLES_EDITAN = ['admin', 'admin-palacio', 'receptor_reposiciones']
let puedeGuardar = false
const CB_MAX_FAILURES = 2
const CB_BACKOFF_MS = 5 * 60 * 1000
const CACHE_KEY = 'penarol_inv_cache'
let realtimeChannel = null
function getCache() { try { return JSON.parse(localStorage.getItem(CACHE_KEY)) } catch { return null } }
// sig identifica la versión exacta del servidor de la que salió la copia
function setCache(ts, sig, data) {
  try { localStorage.setItem(CACHE_KEY, JSON.stringify({ ts, sig, data })) }
  catch { try { localStorage.removeItem(CACHE_KEY) } catch {} }
}

// Versión actual en el servidor (consulta mínima: solo fechas). null si no hay conexión.
async function getRemoteVersion() {
  try {
    const { data, error } = await supabase.from('deposito_state').select('id,updated_at').in('id', [1, 3, 4])
    if (error || !data?.length) return null
    const ms = id => { const u = data.find(r => r.id === id)?.updated_at; return u ? new Date(u).getTime() : 0 }
    return { ts: Math.max(ms(1), ms(3), ms(4)), sig: [ms(1), ms(3), ms(4)].join('|'), row1: ms(1), row4: ms(4) }
  } catch { return null }
}

function buildUsers(usersRow) {
  let users = (usersRow?.deliveries?.length > 0 && usersRow.deliveries[0]?.username)
    ? usersRow.deliveries
    : null
  if (!users) {
    try {
      const raw = JSON.parse(localStorage.getItem(USERS_KEY)) || []
      users = raw.length > 0
        ? raw.map(u => ({ displayName: u.username, ...u, role: u.role || 'admin' }))
        : [...DEFAULT_USERS]
    } catch { users = [...DEFAULT_USERS] }
  }
  // Eliminar usuario legacy con email como username
  users = users.filter(u => u.username !== 'compras@capenarol.com.uy')
  // Siempre garantizar que los usuarios de DEFAULT_USERS estén presentes
  DEFAULT_USERS.forEach(du => {
    if (!users.find(u => u.username === du.username)) users.push(du)
  })
  return users
}

// Las fotos van a Storage y en los datos se guarda solo el enlace. Guardarlas dentro
// de los datos obligaba a descargar unos 10 MB por cada lectura.
const FOTOS_BUCKET = 'indumentaria-fotos'
async function subirFoto(blob) {
  const hash = await crypto.subtle.digest('SHA-256', await blob.arrayBuffer())
  const path = [...new Uint8Array(hash)].map(b => b.toString(16).padStart(2, '0')).join('') + '.jpg'
  const bucket = supabase.storage.from(FOTOS_BUCKET)
  const { error } = await bucket.upload(path, blob, { contentType: 'image/jpeg', cacheControl: '31536000' })
  // El nombre sale del contenido: si ya existe, es la misma foto
  const yaExiste = error && (String(error.statusCode) === '409' || /already exists/i.test(error.message))
  if (error && !yaExiste) throw error
  return bucket.getPublicUrl(path).data.publicUrl
}

// Pide al servidor que mande un mail. Va con la sesión: sin ella el servidor lo rechaza.
async function avisar(ruta, datos) {
  const { data: { session } } = await supabase.auth.getSession()
  return fetch(ruta, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${session?.access_token || ''}` },
    body: JSON.stringify(datos),
  })
}

// Enlaces de los mails: ?token_hash=...&type=recovery (contraseña) o type=email (confirmar cuenta).
// Se usan recién al tocar el botón, porque Outlook abre los enlaces al revisarlos y los gastaría.
const ENLACE = (() => {
  const q = new URLSearchParams(window.location.search)
  const token_hash = q.get('token_hash'), type = q.get('type')
  return token_hash && ['recovery', 'email'].includes(type) ? { token_hash, type } : null
})()

async function loadFromSupabase() {
  // La copia local se usa solo si coincide con la versión del servidor. Usarla sin
  // comprobar mostraría datos viejos y, al guardar, pisaría cambios de otros usuarios.
  const remote = await getRemoteVersion()
  if (!remote) return null
  const cached = getCache()
  if (cached?.data && cached.sig === remote.sig) {
    const { data: usersRow, error } = await supabase.from('deposito_state').select('deliveries').eq('id', 2).single()
    if (!error) {
      console.log('[Load] Copia local al día — sin descarga completa')
      return { ...cached.data, users: buildUsers(usersRow), _maxUpdatedAt: remote.ts }
    }
  }

  console.log('[Load] Cargando desde Supabase')
  const [{ data, error }, { data: usersRow }, { data: utiRow }, { data: alertasRow }] = await Promise.all([
    supabase.from('deposito_state').select('articles,deliveries,movimientos,next_id,next_del,next_mov,updated_at').eq('id', 1).single(),
    supabase.from('deposito_state').select('deliveries').eq('id', 2).single(),
    supabase.from('deposito_state').select('articles,deliveries,movimientos,next_del,updated_at').eq('id', 3).single(),
    supabase.from('deposito_state').select('deliveries,articles,updated_at').eq('id', 4).single(),
  ])
  if (error || !data) { console.error('[Supabase] Error cargando datos:', error?.message, error?.code, error?.details); return null }
  if (!utiRow) { console.error('[Supabase] Error cargando fila id=3 (plantel/reposiciones) — abortando carga para evitar sobreescribir datos'); return null }
  if (!alertasRow) { console.error('[Supabase] Error cargando fila id=4 (descExtras/repoAlertas) — abortando carga para evitar sobreescribir datos'); return null }
  const users = buildUsers(usersRow)
  const rawDeliveries = data.deliveries || []
  const needsMigration = rawDeliveries.some(d => !d.creadoPor)
  const deliveries = needsMigration
    ? rawDeliveries.map(d => d.creadoPor ? d : { ...d, creadoPor: 'Emiliano Domínguez' })
    : rawDeliveries
  if (needsMigration) {
    supabase.from('deposito_state').upsert({ id: 1, articles: data.articles, deliveries, movimientos: data.movimientos, next_id: data.next_id, next_del: data.next_del, next_mov: data.next_mov })
      .then(({ error }) => { if (error) console.error('Error migrando creadoPor:', error.message) })
  }
  const result = {
    articles: (data.articles || []).map(a => ({
      ...a, sizes: (a.sizes || []).map(s => ({ talle: s.talle, qty: Number(s.qty)||0, min: Number(s.min)||0 }))
    })),
    deliveries,
    movimientos: data.movimientos || [],
    nextId: data.next_id || 1,
    nextDel: data.next_del || 1,
    nextMov: data.next_mov || 1,
    users,
    camisetasUtileria: utiRow?.articles || [],
    reposiciones: utiRow?.deliveries || [],
    nextRep: utiRow?.next_del || 1,
    plantel: utiRow?.movimientos || [],
    repoAlertas: alertasRow?.deliveries || [],
    descExtras: alertasRow?.articles || [],
    _maxUpdatedAt: Math.max(
      data?.updated_at ? new Date(data.updated_at).getTime() : 0,
      utiRow?.updated_at ? new Date(utiRow.updated_at).getTime() : 0,
      alertasRow?.updated_at ? new Date(alertasRow.updated_at).getTime() : 0,
    ) || null,
  }
  if (result._maxUpdatedAt) { const { _maxUpdatedAt, ...toCache } = result; setCache(result._maxUpdatedAt, remote.sig, toCache) }
  return result
}

async function saveToSupabase(db, isManualSave = false, isFlush = false) {
  if (!puedeGuardar) return true // usuario de solo lectura: no hay nada que guardar
  if (savesBlocked && !isManualSave) return false
  if (!isManualSave && manualSaveInProgress) return true
  // Circuit breaker: skip auto-saves while paused, but allow manual saves and visibility flush through
  if (!isManualSave && !isFlush && cbOpenUntil > Date.now()) {
    console.warn('[Save] Circuit breaker activo — guardado automático pausado hasta', new Date(cbOpenUntil).toLocaleTimeString())
    return false
  }
  ownSaveTimestamp = Date.now()
  const now = new Date().toISOString()
  const rows = [
    { id: 1, articles: db.articles, deliveries: db.deliveries, movimientos: db.movimientos, next_id: db.nextId, next_del: db.nextDel, next_mov: db.nextMov, updated_at: now },
    { id: 3, articles: db.camisetasUtileria || [], deliveries: db.reposiciones || [], movimientos: db.plantel || [], next_id: 0, next_del: db.nextRep || 1, next_mov: 0, updated_at: now },
    { id: 4, deliveries: db.repoAlertas || [], articles: db.descExtras || [], updated_at: now },
  ]
  const maxAttempts = isManualSave ? 3 : 2
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    if (!isManualSave && manualSaveInProgress) return false
    if (attempt > 1) await new Promise(r => setTimeout(r, 3000))
    const r1 = await supabase.from('deposito_state').upsert(rows[0])
    const r4 = await supabase.from('deposito_state').upsert(rows[2])
    // Row 3 uses an RPC with SET LOCAL statement_timeout = '120s'; updated_at set by NOW() server-side
    const r3 = await supabase.rpc('upsert_row3', {
      p_articles: rows[1].articles,
      p_deliveries: rows[1].deliveries,
      p_movimientos: rows[1].movimientos,
      p_next_del: rows[1].next_del
    })
    if (!r1.error && !r3.error && !r4.error) {
      ownSaveTimestamp = Date.now()
      cbFailures = 0
      cbOpenUntil = 0
      if (isManualSave) savesBlocked = false
      // Copia local solo si lo último del servidor es lo que se acaba de guardar
      const saved = await getRemoteVersion()
      const nowMs = new Date(now).getTime()
      if (saved && saved.row1 === nowMs && saved.row4 === nowMs) setCache(saved.ts, saved.sig, db)
      try { realtimeChannel?.send({ type: 'broadcast', event: 'saved', payload: { ts: ownSaveTimestamp } }) } catch {}
      return true
    }
    if (r1.error) console.error(`[Save] Error fila 1 (intento ${attempt}):`, r1.error.message, r1.error.code)
    if (r3.error) console.error(`[Save] Error fila 3 (intento ${attempt}):`, r3.error.message, r3.error.code)
    if (r4.error) console.error(`[Save] Error fila 4 (intento ${attempt}):`, r4.error.message, r4.error.code)
  }
  if (!isManualSave) {
    cbFailures++
    if (cbFailures >= CB_MAX_FAILURES) {
      cbOpenUntil = Date.now() + CB_BACKOFF_MS
      cbFailures = 0
      console.warn('[Save] Circuit breaker abierto — guardados automáticos pausados 5 minutos')
    }
  }
  return false
}

function fmt(n) { return Number(n).toLocaleString('es-UY') }
function total(a) { return a.sizes.reduce((s,x) => s + x.qty, 0) }
function removeZeroStock(articles) {
  const active = articles.filter(a => total(a) > 0)
  const removed = articles.filter(a => total(a) === 0)
  removed.forEach(r => {
    const photos = r.photos?.length ? r.photos : (r.photo ? [r.photo] : [])
    if (!photos.length) return
    for (let i = 0; i < active.length; i++) {
      if (active[i].code === r.code && !active[i].photos?.length && !active[i].photo) {
        active[i] = {...active[i], photos}
      }
    }
  })
  return active
}
// Devuelve al depósito lo de una entrega. Si el artículo salió de la lista por quedar
// sin stock, lo vuelve a crear. Mismo criterio que ind_confirmar_entrega en la base.
function restituirStock(articulos, lines) {
  const articles = articulos.map(a => ({...a, sizes:a.sizes.map(z=>({...z}))}))
  ;(lines || []).forEach(l => {
    let a = articles.find(x => x.code === l.code && (!l.ubic || x.ubic === l.ubic))
    if (!a) a = articles.find(x => x.code === l.code)
    if (!a) {
      a = { id: Date.now() + articles.length, code: l.code, name: l.name || l.code, cat: '', ubic: l.ubic || '', sizes: [], photos: [] }
      articles.push(a)
    }
    let z = a.sizes.find(x => x.talle === l.talle)
    if (!z) { z = { talle: l.talle, qty: 0 }; a.sizes.push(z) }
    z.qty += l.qty
  })
  return articles
}
function ini(name) {
  const p = (name||'').trim().split(/\s+/)
  return ((p[0]||'')[0]||'').toUpperCase() + ((p[1]||'')[0]||'').toUpperCase()
}
function sizesLabel(a) {
  const t = a.sizes.map(s => s.talle)
  if(t.length === 1 && t[0] === 'Único') return 'Único'
  const present = ['S','M','L','XL','XXL'].filter(o => t.includes(o))
  if(present.length === 0) return t.join(', ')
  if(present.length === 1) return present[0]
  return present[0] + '–' + present[present.length - 1]
}
function today() {
  const d = new Date()
  return String(d.getDate()).padStart(2,'0') + '/' + String(d.getMonth()+1).padStart(2,'0') + '/' + d.getFullYear()
}
function normFecha(s) {
  if (!s) return null
  const p = String(s).trim().split('/')
  if (p.length !== 3) return s
  const dd = String(Number(p[0])).padStart(2,'0')
  const mm = String(Number(p[1])).padStart(2,'0')
  let yyyy = Number(p[2])
  if (yyyy < 100) yyyy += 2000
  return `${dd}/${mm}/${yyyy}`
}
// Ciclo de liquidación 20→20: día 1-20 queda en el mismo mes, día 21-31 pasa al mes siguiente
function cicloKey(dateStr) {
  const p = (dateStr||'').split('/')
  if (p.length !== 3) return null
  let dd = Number(p[0]), mm = Number(p[1]), yyyy = Number(p[2])
  if (yyyy < 100) yyyy += 2000
  if (dd > 20) { mm += 1; if (mm > 12) { mm = 1; yyyy += 1 } }
  return String(mm).padStart(2,'0') + '/' + yyyy
}
// Etiqueta legible para el ciclo: "Julio - Agosto 2026"
function cicloLabel(mesKey) {
  const MESES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
  const [mm, yyyy] = (mesKey||'').split('/').map(Number)
  if (!mm || !yyyy) return mesKey||''
  const prevMm = mm === 1 ? 12 : mm - 1
  return `${MESES[prevMm]} - ${MESES[mm]} ${yyyy}`
}
function isLow(a) { return a.sizes.some(s => (s.min||0) > 0 && s.qty <= (s.min||0)) }


export default function App() {
  const [db, setDb] = useState(EMPTY_DB)
  const [loading, setLoading] = useState(true)
  const [loadError, setLoadError] = useState(false)
  const [view, setView] = useState('panel')
  const [selectedId, setSelectedId] = useState(null)
  const [selectedCode, setSelectedCode] = useState(null)
  const [search, setSearch] = useState('')
  const [cat, setCat] = useState('Todas')
  const [filterUbic, setFilterUbic] = useState('')
  const [filterShelf, setFilterShelf] = useState('')
  const [modal, setModal] = useState(null)
  const [confirm, setConfirm] = useState(null)
  const [editing, setEditing] = useState(null)
  const [movFilter, setMovFilter] = useState('Todos')
  const [delFilterReceptor, setDelFilterReceptor] = useState('')
  const [delFilterDisciplina, setDelFilterDisciplina] = useState('')
  const [delFilterPersona, setDelFilterPersona] = useState('')
  const [delFilterPaga, setDelFilterPaga] = useState('')
  const [delFilterPrenda, setDelFilterPrenda] = useState('')
  const [selectedDeliveryId, setSelectedDeliveryId] = useState(null)
  const [remitoSelIds, setRemitoSelIds] = useState(null)
  const [movsExpanded, setMovsExpanded] = useState(false)
  const [photoPreview, setPhotoPreview] = useState(null)
  const [selectedReceptor, setSelectedReceptor] = useState(null)
  const [utiFilter, setUtiFilter] = useState('')
  const [utiFilterJugador, setUtiFilterJugador] = useState('')
  const [utiFilterTipo, setUtiFilterTipo] = useState('')
  const [utiFilterTemp, setUtiFilterTemp] = useState('')
  const [utiFilterModelo, setUtiFilterModelo] = useState('')
  const [utiFilterUbic, setUtiFilterUbic] = useState('')
  const [utiFiltersOpen, setUtiFiltersOpen] = useState(false)
  const [utiForm, setUtiForm] = useState({ tipo:'', competicion:'', numero:'', jugador:'', talle:'S', modelo:'', estampado:'', parches:'', detalle:'', temporada:'', cantidad:1, utiEstante:'1', utiAltura:'A', photos:[], id:null })
  const [utiModal, setUtiModal] = useState(false)
  const [utiDetalle, setUtiDetalle] = useState(null)
  const [syncBanner, setSyncBanner] = useState(false)
  const [saveStatus, setSaveStatus] = useState('idle')
  const [repForm, setRepForm] = useState({ editId:null, concepto:'', descuento:true, rows:[], extraRows:[], fechaPartido:'', observaciones:'' })
  const [repObsEdit, setRepObsEdit] = useState(null)
  const [repModal, setRepModal] = useState(false)
  const [repSaving, setRepSaving] = useState(false)
  const [repDetail, setRepDetail] = useState(null)
  const [repResumen, setRepResumen] = useState(null)
  const [repDesglose, setRepDesglose] = useState(null)
  const [resumenMesSel, setResumenMesSel] = useState(null)
  const [showUnidadesDesglose, setShowUnidadesDesglose] = useState(false)
  const [talleDetalle, setTalleDetalle] = useState(null)
  const [repararRanking, setRepararRanking] = useState(null)
  const [rankingDetalle, setRankingDetalle] = useState(null)
  const [devModal, setDevModal] = useState(null) // {delivery, step:'select'|'ubicacion', selectedLines:[], ubicacion:''}
  const [repFilterTorneo, setRepFilterTorneo] = useState('')
  const [repConceptoEdit, setRepConceptoEdit] = useState(null)
  const [disciplinaEdit, setDisciplinaEdit] = useState(null)
  const [editDelivery, setEditDelivery] = useState(null)
  const [pumaMetric, setPumaMetric] = useState('unidades')
  const [cartLines, setCartLines] = useState([])
  const [cartPickerCode, setCartPickerCode] = useState(null)
  const [cartPickerUbic, setCartPickerUbic] = useState('')
  const [cartPickerTalle, setCartPickerTalle] = useState('')
  const [cartPickerQty, setCartPickerQty] = useState('')
  const [repTab, setRepTab] = useState('reposiciones')
  const [plantelForm, setPlantelForm] = useState({id:null,numero:'',nombre:'',posicion:'Jugador',talleCamiseta:'L',cantCamiseta:1,talleShort:'L',cantShort:1})
  const [plantelModal, setPlantelModal] = useState(false)
  const [plantelModalSection, setPlantelModalSection] = useState(null)
  const [descExtraModal, setDescExtraModal] = useState(false)
  const [descExtraForm, setDescExtraForm] = useState({jugadorNombre:'',jugadorNumero:'',jugadorLibre:false,articulo:'',precio:0,cantidad:1,estampado:0,fecha:'',observaciones:''})
  const [extrasExpandedKey, setExtrasExpandedKey] = useState(null)
  const [descExtraDetail, setDescExtraDetail] = useState(null)
  const [selectedPlantelId, setSelectedPlantelId] = useState(null)
  const [plantelHoverRow, setPlantelHoverRow] = useState(null)
  const [rechazarModal, setRechazarModal] = useState({ delId: null, motivo: '' })
  const [receptorTab, setReceptorTab] = useState('entregas')
  const [toast, setToast] = useState('')
  const [sidebarOpen, setSidebarOpen] = useState(false)
  const [depositosOpen, setDepositosOpen] = useState(false)
  const [reposicionesOpen, setReposicionesOpen] = useState(false)
  const [session, setSession] = useState(() => ENLACE ? null : (localStorage.getItem(SESSION_KEY) || null))
  const [loginView, setLoginView] = useState(ENLACE ? ENLACE.type : 'login')
  const [loginForm, setLoginForm] = useState({ user:'', pass:'', err:'' })
  const [regForm, setRegForm] = useState({ displayName:'', email:'', telefono:'', cargo:'', categoria:'', division:'', pass:'', pass2:'', err:'' })
  const [forgotForm, setForgotForm] = useState({ email:'', newPass:'', newPass2:'', step:1, err:'' })
  const [changePassForm, setChangePassForm] = useState({ current:'', newPass:'', newPass2:'', err:'' })
  const [userMgmt, setUserMgmt] = useState({ list:[], newUser:'', newPass:'', err:'' })
  const toastTimer = useRef(null)
  const saveTimer = useRef(null)
  const saveEnabled = useRef(false)
  const initialLoadDone = useRef(false)
  const hasPendingSave = useRef(false)
  const dbRef = useRef(db)
  const repFormSnapshotRef = useRef(null)
  const repSavedRef = useRef(false)
  const repDirtyRef = useRef(false)
  const repInitializedRef = useRef(false)
  const manualSavingRef = useRef(false)

  // delivery/devolución form
  const [nd, setNd] = useState({ mode:'entrega', tipoPrestamo:false, persona:'', receptor:'', disciplina:'', fecha:'', cCode:'', cSearch:'', cUbic:'', cTalle:'', cQty:'', paga:null, estampados:[], lines:[], toUser:'', obs:'' })
  // new article form
  const [na, setNa] = useState({ code:'', name:'', cat:'Entrenamiento', tipo:'adulto', precio:'', detalle:'', tallesArr:[], tallesMins:{}, tallesQty:{}, estante:'1', altura:'A' })
  // reponer form
  const [rep, setRep] = useState({ qtys:{} })
  // ajuste form
  const [aj, setAj] = useState({ talle:'', cantidad:'' })
  // mover form
  const [mv, setMv] = useState({ qtys:{}, estante:'1', altura:'A' })

  // Validar sesión de Supabase Auth al iniciar. Si no hay sesión activa en el servidor,
  // limpiar el SESSION_KEY de localStorage para forzar re-login.
  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session: authSession } }) => {
      if (!authSession && localStorage.getItem(SESSION_KEY)) {
        localStorage.removeItem(SESSION_KEY)
        setSession(null)
      }
    })
  }, [])

  // Keep dbRef current so visibilitychange flush always sees latest state
  // Also backup to localStorage so unsaved changes survive a tab close while Supabase is down
  useEffect(() => {
    dbRef.current = db
    if (saveEnabled.current) {
      try { localStorage.setItem('penarol_inv_backup', JSON.stringify({ data: db, ts: Date.now() })) } catch {}
    }
  }, [db])

  // Los datos se cargan recién con la sesión iniciada: sin ella la base no entrega nada
  useEffect(() => {
    if (!session) return
    let vigente = true
    initialLoadDone.current = false
    setLoadError(false)
    setLoading(true)
    loadFromSupabase().then(data => {
      if (!vigente) return
      if (data) {
        if (data._maxUpdatedAt) ownSaveTimestamp = data._maxUpdatedAt
        const { _maxUpdatedAt, ...rest } = data
        setDb({...rest, articles: removeZeroStock(rest.articles || [])})
        saveEnabled.current = true
        savesBlocked = false
        setSyncBanner(false)
        setSaveStatus('saved')
      } else {
        setLoadError(true)
      }
      setLoading(false)
    })
    return () => { vigente = false }
  }, [session])

  const doLoadSync = () => {
    showToast('Cargando datos del servidor…')
    loadFromSupabase().then(data => {
      if (data) {
        if (data._maxUpdatedAt) ownSaveTimestamp = data._maxUpdatedAt
        savesBlocked = false
        const { _maxUpdatedAt, ...rest } = data
        setDb({...rest, articles: removeZeroStock(rest.articles || [])})
        showToast('Datos actualizados. Guardado reactivado.')
        setSaveStatus('saved')
        setSyncBanner(false)
      } else {
        showToast('No se pudo conectar al servidor. Intentá de nuevo.')
      }
    })
  }

  const dismissSyncBanner = () => {
    ownSaveTimestamp = Date.now()
    savesBlocked = false
    setSyncBanner(false)
  }

  useEffect(() => {
    const checkConflict = (remoteTs) => {
      if (remoteTs > ownSaveTimestamp + 60000) {
        savesBlocked = true
        setSyncBanner(true)
      }
    }
    // Realtime broadcast — detección instantánea sin consultas a la DB
    const channel = supabase.channel('dep-sync')
      .on('broadcast', { event: 'saved' }, ({ payload }) => {
        if (payload?.ts) checkConflict(payload.ts)
      })
      .subscribe()
    realtimeChannel = channel
    // Fallback cada 5 min por si se perdió algún broadcast (tab cerrada, red caída)
    const interval = setInterval(async () => {
      try {
        const { data: rows } = await supabase.from('deposito_state').select('id,updated_at').in('id', [1, 3, 4])
        if (rows?.length) {
          const remoteTs = rows.reduce((max, row) => {
            const t = row.updated_at ? new Date(row.updated_at).getTime() : 0
            return Math.max(max, t)
          }, 0)
          checkConflict(remoteTs)
        }
      } catch {}
    }, 5 * 60 * 1000)
    return () => {
      supabase.removeChannel(channel)
      realtimeChannel = null
      clearInterval(interval)
    }
  }, [])

  // Redirect to inventario if the selected article was deleted (reached stock 0)
  useEffect(() => {
    if (view === 'detalle' && selectedId !== null && !db.articles.find(a => a.id === selectedId)) {
      setView('inventario')
    }
  }, [db.articles, view, selectedId])

  // Track whether the user has made changes in the rep modal since it was opened
  useEffect(() => {
    if (!repModal) return
    if (!repInitializedRef.current) { repInitializedRef.current = true; return }
    repDirtyRef.current = true
  }, [repForm])

  // Save to Supabase whenever data changes (debounced 10s).
  // Skip the first fire right after the initial load to avoid overwriting data that
  // another session saved between our load and our first debounce tick.
  useEffect(() => {
    if (loading || !saveEnabled.current) return
    if (!initialLoadDone.current) { initialLoadDone.current = true; return }
    clearTimeout(saveTimer.current)
    hasPendingSave.current = true
    setSaveStatus('pending')
    saveTimer.current = setTimeout(async () => {
      hasPendingSave.current = false
      if (manualSavingRef.current) return
      setSaveStatus('saving')
      const ok = await saveToSupabase(db)
      if (ok) {
        setSaveStatus('saved')
      } else {
        setSaveStatus(savesBlocked ? 'conflict' : 'error')
        showToast('Error al guardar. Verificá la conexión.')
      }
    }, 10000)
  }, [db, loading])

  // Flush any pending save immediately when tab is hidden (mobile: switch app / close tab).
  // Only flush if there is actually a pending debounce save — never write stale load data.
  useEffect(() => {
    const flush = () => {
      if (!saveEnabled.current || !hasPendingSave.current) return
      clearTimeout(saveTimer.current)
      hasPendingSave.current = false
      saveToSupabase(dbRef.current, false, true)
    }
    document.addEventListener('visibilitychange', flush)
    return () => document.removeEventListener('visibilitychange', flush)
  }, [])

  // Redirect to inventario if selected article code no longer exists
  useEffect(() => {
    if (view === 'detalle' && selectedCode !== null && !db.articles.find(a => a.code === selectedCode)) {
      setView('inventario')
      setSelectedCode(null)
    }
  }, [db.articles, view, selectedCode])

  const saveUsers = async (list, eliminado = null) => {
    // Fetch latest from Supabase first to avoid overwriting users registered from another session
    const { data: latest, error: latestError } = await supabase.from('deposito_state').select('deliveries').eq('id', 2).single()
    if (latestError) { console.error('Error leyendo usuarios:', latestError.message); showToast('⚠ Error al guardar usuarios. Verificá la conexión.'); return }
    const remoteUsers = (latest?.deliveries?.length > 0 && latest.deliveries[0]?.username) ? latest.deliveries : []
    // Merge: start with remote list, then apply all local changes on top
    const merged = [...remoteUsers]
    list.forEach(u => {
      const idx = merged.findIndex(r => r.username === u.username)
      if (idx >= 0) merged[idx] = u
      else merged.push(u)
    })
    DEFAULT_USERS.forEach(du => { if (!merged.find(u => u.username === du.username)) merged.push(du) })
    const limpios = merged.filter(u => u.username !== eliminado).map(({ password: _p, ...u }) => u) // las contraseñas viven solo en Supabase Auth
    setDb(prev => ({ ...prev, users: limpios }))
    supabase.from('deposito_state').upsert({ id: 2, deliveries: limpios })
      .then(({ error }) => { if (error) { console.error('Error guardando usuarios:', error.message); showToast('⚠ Error al guardar usuarios. Verificá la conexión.') } })
  }
  const doLogin = async () => {
    const usernameInput = loginForm.user.trim().toLowerCase()
    const email = usernameInput === 'compras' ? 'compras@deposito.internal' : usernameInput
    if (!email.includes('@')) { setLoginForm(p => ({...p, err:'Usuario o contraseña incorrectos.'})); return }
    const { error: authError } = await supabase.auth.signInWithPassword({ email, password: loginForm.pass })
    if (authError) { setLoginForm(p => ({...p, err: (authError.code === 'email_not_confirmed' || /not confirmed/i.test(authError.message)) ? 'Falta confirmar tu correo: buscá el mail que te enviamos y tocá el enlace.' : 'Usuario o contraseña incorrectos.'})); return }
    const { data: found, error: userError } = await supabase.rpc('ind_ingresar')
    const rechazar = async (err) => { await supabase.auth.signOut({ scope: 'local' }); setLoginForm(p => ({...p, err})) }
    if (userError) return rechazar('No se pudo verificar tu usuario. Intentá de nuevo.')
    if (!found) return rechazar('Usuario o contraseña incorrectos.')
    if (found.status === 'pendiente') return rechazar('Tu cuenta está pendiente de aprobación por el administrador.')
    if (found.nuevo) avisar('/api/notify-registro', {}).catch(() => {}) // primer ingreso: avisa al administrador
    localStorage.setItem(SESSION_KEY, found.username); setSession(found.username); setLoginForm({user:'',pass:'',err:''})
  }
  const doRegister = async () => {
    const { displayName, email, telefono, cargo, categoria, division, pass, pass2 } = regForm
    if(!displayName.trim()) { setRegForm(p=>({...p,err:'Ingresá tu nombre completo.'})); return }
    if(!email.trim() || !email.includes('@')) { setRegForm(p=>({...p,err:'Ingresá un correo electrónico válido.'})); return }
    if(!telefono.trim()) { setRegForm(p=>({...p,err:'Ingresá tu teléfono.'})); return }
    if(!cargo) { setRegForm(p=>({...p,err:'Seleccioná tu cargo.'})); return }
    if(!CARGOS_SIN_SECTOR.includes(cargo) && !categoria) { setRegForm(p=>({...p,err:'Seleccioná tu sector.'})); return }
    if(!CARGOS_SIN_SECTOR.includes(cargo) && ['Juveniles','Juveniles Femenino'].includes(categoria) && cargo !== 'Coordinación' && !division) { setRegForm(p=>({...p,err:'Seleccioná tu división.'})); return }
    if(!pass || pass.length < 6) { setRegForm(p=>({...p,err:'La contraseña debe tener al menos 6 caracteres.'})); return }
    if(pass !== pass2) { setRegForm(p=>({...p,err:'Las contraseñas no coinciden.'})); return }
    const username = email.trim().toLowerCase()
    // El usuario se agrega a la lista como receptor en su primer ingreso (ind_ingresar)
    const { data: reg, error: regError } = await supabase.auth.signUp({ email: username, password: pass, options: {
      emailRedirectTo: window.location.origin,
      data: { app:'indumentaria', displayName:displayName.trim(), telefono:telefono.trim(), cargo, categoria, division }
    } })
    if(regError?.code === 'user_already_exists' || (!regError && reg?.user && !reg.user.identities?.length)) { setRegForm(p=>({...p,err:'Ya existe una cuenta con ese correo.'})); return }
    if(regError) { setRegForm(p=>({...p,err:'No se pudo crear la cuenta. Intentá de nuevo en unos minutos.'})); return }
    await supabase.auth.signOut({ scope: 'local' })
    setLoginView('registered')
    setRegForm({ displayName:'', email:'', telefono:'', cargo:'', categoria:'', division:'', pass:'', pass2:'', err:'' })
  }
  const doLogout = async () => {
    // Guardar lo pendiente antes de salir: sin sesión la base ya no acepta cambios
    clearTimeout(saveTimer.current)
    if (puedeGuardar && hasPendingSave.current) {
      showToast('Guardando antes de salir…')
      if (await saveToSupabase(dbRef.current, false, true)) hasPendingSave.current = false
      else if (!window.confirm('Hay cambios que no se pudieron guardar. ¿Salir igual y perderlos?')) return
      hasPendingSave.current = false
    }
    saveEnabled.current = false
    savesBlocked = false
    setSyncBanner(false)
    await supabase.auth.signOut({ scope: 'local' })
    localStorage.removeItem(SESSION_KEY)
    try { localStorage.removeItem(CACHE_KEY) } catch {}
    setSession(null)
    setDb(EMPTY_DB)
    setView('panel')
  }
  // Evita pedir dos veces el mismo mail mientras se espera la respuesta
  const enviandoRef = useRef(false)
  const [enviando, setEnviando] = useState(false)
  const conEspera = async (accion) => {
    if (enviandoRef.current) return
    enviandoRef.current = true; setEnviando(true)
    try { await accion() } finally { enviandoRef.current = false; setEnviando(false) }
  }
  // ---- Enlaces de los mails ----
  const enlaceUsado = useRef(false)
  const usarEnlace = async () => {
    if (enlaceUsado.current) return true
    const { error } = await supabase.auth.verifyOtp(ENLACE)
    if (!error) enlaceUsado.current = true
    return !error
  }
  const salirDelEnlace = () => { window.location.replace(window.location.origin) }
  const terminarEnlace = async (aviso) => {
    await supabase.auth.signOut({ scope: 'local' })
    localStorage.removeItem(SESSION_KEY)
    try { localStorage.removeItem(CACHE_KEY) } catch {}
    window.history.replaceState(null, '', window.location.pathname)
    setForgotForm({ email:'', newPass:'', newPass2:'', step:1, err:'' })
    setLoginForm({ user:'', pass:'', err:'', ok:aviso })
    setLoginView('login')
  }
  const doConfirmarCorreo = async () => {
    if (!await usarEnlace()) { setForgotForm(p=>({...p,err:'El enlace venció o ya se usó. Probá ingresar; si no podés, pedí uno nuevo desde "¿Olvidaste tu contraseña?".'})); return }
    terminarEnlace('Correo confirmado. Ya podés ingresar.')
  }
  const doForgotStep1 = async () => {
    const email = forgotForm.email.trim().toLowerCase()
    if(!email) { setForgotForm(p=>({...p,err:'Ingresá tu correo.'})); return }
    const { error } = await supabase.auth.resetPasswordForEmail(email, {
      redirectTo: window.location.origin
    })
    if (error) { setForgotForm(p=>({...p,err:'No se pudo enviar el correo. Intentá de nuevo en unos minutos.'})); return }
    setForgotForm(p=>({...p,step:2,err:''}))
  }
  const doForgotStep2 = async () => {
    const { newPass, newPass2 } = forgotForm
    if(!newPass || newPass.length < 6) { setForgotForm(p=>({...p,err:'La contraseña debe tener al menos 6 caracteres.'})); return }
    if(newPass !== newPass2) { setForgotForm(p=>({...p,err:'Las contraseñas no coinciden.'})); return }
    if (!await usarEnlace()) { setForgotForm(p=>({...p,err:'El enlace venció o ya se usó. Pedí uno nuevo.'})); return }
    const { error } = await supabase.auth.updateUser({ password: newPass })
    if(error) { setForgotForm(p=>({...p,err: error.code === 'same_password' ? 'Elegí una contraseña distinta a la anterior.' : 'No se pudo actualizar. Intentá de nuevo.'})); return }
    terminarEnlace('Contraseña actualizada. Ya podés ingresar.')
  }
  const doChangePass = async () => {
    const { current, newPass, newPass2 } = changePassForm
    if(!newPass || newPass.length < 6) { setChangePassForm(p=>({...p,err:'La nueva contraseña debe tener al menos 6 caracteres.'})); return }
    if(newPass !== newPass2) { setChangePassForm(p=>({...p,err:'Las contraseñas no coinciden.'})); return }
    const email = session === 'compras' ? 'compras@deposito.internal' : session
    const { error: reAuthError } = await supabase.auth.signInWithPassword({ email, password: current })
    if (reAuthError) { setChangePassForm(p=>({...p,err:'La contraseña actual es incorrecta.'})); return }
    const { error: updateError } = await supabase.auth.updateUser({ password: newPass })
    if (updateError) { setChangePassForm(p=>({...p,err:'Error al actualizar. Intentá de nuevo.'})); return }
    setChangePassForm({ current:'', newPass:'', newPass2:'', err:'' })
    closeModal()
    showToast('Contraseña actualizada correctamente.')
  }
  const openUserMgmt = () => { setUserMgmt({ list:db.users, newUser:'', newPass:'', newDisplayName:'', newRole:'receptor', err:'' }); setModal('usuarios') }
  const addUser = () => {
    // Solo reserva el rol: la contraseña la crea la persona al registrarse con ese correo
    const u = userMgmt.newUser.trim().toLowerCase()
    if(!u.includes('@')) { setUserMgmt(x=>({...x,err:'Ingresá el correo de la persona.'})); return }
    if(userMgmt.list.find(x => x.username.toLowerCase()===u.toLowerCase())) { setUserMgmt(x=>({...x,err:'Ese usuario ya existe.'})); return }
    const displayName = userMgmt.newDisplayName.trim() || u
    const list = [...userMgmt.list, {username:u, email:u, role:userMgmt.newRole||'receptor', displayName, status:'aprobado'}]
    saveUsers(list)
    setUserMgmt(x=>({...x,list,newUser:'',newPass:'',newDisplayName:'',newRole:'receptor',err:''}))
  }
  const deleteUser = (username) => {
    if(username === session) { showToast('No podés eliminar tu propio usuario.'); return }
    const u = db.users.find(x => x.username === username)
    if (!window.confirm(`¿Eliminar a ${u?.displayName || username}? No va a poder ingresar más.`)) return
    const list = userMgmt.list.filter(u => u.username !== username)
    saveUsers(list, username)
    setUserMgmt(x=>({...x,list}))
  }
  const approveUser = (username) => {
    const list = db.users.map(u => u.username===username ? {...u, status:'aprobado'} : u)
    saveUsers(list)
    setUserMgmt(x=>({...x, list}))
    showToast('Usuario aprobado.')
  }
  const rejectUser = (username) => {
    const u = db.users.find(x => x.username === username)
    if (!window.confirm(`¿Rechazar y eliminar a ${u?.displayName || username}? Esta acción no se puede deshacer.`)) return
    const list = db.users.filter(u => u.username !== username)
    saveUsers(list, username)
    setUserMgmt(x=>({...x, list}))
    showToast('Usuario rechazado y eliminado.')
  }

  const showToast = useCallback((msg) => {
    setToast(msg)
    clearTimeout(toastTimer.current)
    toastTimer.current = setTimeout(() => setToast(''), 2600)
  }, [])

  const closeModal = () => setModal(null)
  const byCode = (code) => db.articles.find(a => a.code === code)
  const curCode = () => selectedCode || ''

  const goView = (v) => { setView(v); setSearch(''); setDelFilterPersona(''); setSidebarOpen(false); if(v==='reposiciones') setReposicionesOpen(true) }
  const openDetail = (code) => { setSelectedCode(code); setView('detalle'); setSidebarOpen(false) }

  // ---- Entregas / Devoluciones ----
  const openEntrega = () => { setNd({ mode:'entrega', tipoPrestamo:false, persona:'', receptor:'', disciplina:'', cCode:'', cSearch:'', cUbic:'', cTalle:'', cQty:'', paga:null, estampados:[], lines:[], toUser:'', obs:'' }); setModal('entrega') }
  const openDevolucion = () => { setNd({ mode:'devolucion', tipoPrestamo:false, persona:'', receptor:'', disciplina:'', cCode:'', cSearch:'', cTalle:'', cQty:'', paga:null, estampados:[], lines:[], toUser:'', obs:'' }); setModal('entrega') }
  const openEntregaFromDetail = () => { const a = byCode(selectedCode); setNd({ mode:'entrega', tipoPrestamo:false, persona:'', receptor:'', disciplina:'', cCode:a?a.code:'', cSearch:'', cTalle:'', cQty:'', paga:null, estampados:[], lines:[], toUser:'', obs:'' }); setModal('entrega') }
  const openDevolucionFromDetail = () => { const a = byCode(selectedCode); setNd({ mode:'devolucion', tipoPrestamo:false, persona:'', receptor:'', disciplina:'', cCode:a?a.code:'', cSearch:'', cTalle:'', cQty:'', paga:null, estampados:[], lines:[], toUser:'', obs:'' }); setModal('entrega') }

  const ndAddLine = () => {
    const qty = parseInt(nd.cQty, 10)
    if(!nd.cCode || !nd.cTalle || !qty || qty <= 0) { showToast('Completá artículo, talle y cantidad.'); return }
    const ndUbicsAll = [...new Set(db.articles.filter(a => a.code === nd.cCode).map(a => a.ubic).filter(Boolean))]
    if(ndUbicsAll.length > 1 && !nd.cUbic) { showToast('Seleccioná la ubicación primero.'); return }
    const ubicToUse = nd.cUbic || (ndUbicsAll[0] || '')
    if(nd.mode !== 'devolucion') {
      const srcArts = db.articles.filter(a => a.code === nd.cCode && (!ubicToUse || a.ubic === ubicToUse))
      const avail = srcArts.reduce((s,a) => s+(a.sizes.find(x=>x.talle===nd.cTalle)?.qty||0), 0)
      const already = nd.lines.filter(l => l.code === nd.cCode && l.talle === nd.cTalle && l.ubic === ubicToUse).reduce((s,l) => s+l.qty, 0)
      if(avail === 0 || qty + already > avail) { showToast('Stock insuficiente ('+(avail-already)+' disp.).'); return }
    }
    const artName = db.articles.find(a => a.code === nd.cCode)?.name || nd.cCode
    setNd(p => ({...p, lines:[...p.lines,{code:nd.cCode,talle:nd.cTalle,qty,ubic:ubicToUse,name:artName}], cTalle:'', cQty:''}))
  }

  const addToCart = () => {
    const qty = parseInt(cartPickerQty, 10)
    if (!cartPickerCode || !cartPickerTalle || !qty || qty <= 0) { showToast('Elegí talle y cantidad.'); return }
    const artsForCode = db.articles.filter(a => a.code === cartPickerCode)
    const artName = artsForCode[0]?.name || cartPickerCode
    const entriesWithStock = artsForCode.filter(a => a.sizes.reduce((s,z) => s+z.qty, 0) > 0)
    const needsUbic = entriesWithStock.length > 1
    if (needsUbic && !cartPickerUbic) { showToast('Elegí la ubicación primero.'); return }
    const relevantArts = needsUbic ? artsForCode.filter(a => a.ubic === cartPickerUbic) : artsForCode
    const sizeMap = {}
    relevantArts.forEach(a => a.sizes.forEach(s => { sizeMap[s.talle] = (sizeMap[s.talle] || 0) + s.qty }))
    const avail = sizeMap[cartPickerTalle] || 0
    const already = cartLines.filter(l => l.code === cartPickerCode && l.talle === cartPickerTalle && l.ubic === (needsUbic ? cartPickerUbic : l.ubic)).reduce((s, l) => s + l.qty, 0)
    if (avail === 0 || qty + already > avail) { showToast(`Stock insuficiente (${avail - already} disp.).`); return }
    const ubicLine = needsUbic ? cartPickerUbic : (relevantArts[0]?.ubic || '')
    const line = { code: cartPickerCode, talle: cartPickerTalle, qty, name: artName, ubic: ubicLine }
    setCartLines(p => [...p, line])
    setCartPickerCode(null); setCartPickerUbic(''); setCartPickerTalle(''); setCartPickerQty('')
  }

  const openCartConfirm = () => {
    setNd(p => ({ ...p, mode: 'entrega', lines: cartLines, cCode: '', cSearch: '', cTalle: '', cQty: '' }))
    setCartLines([])
    setModal('entrega')
  }

  const buildPedidoHtml = (lines, persona, receptor, disciplina, fecha) => {
    const grouped = []
    lines.forEach(l => {
      let g = grouped.find(g => g.code === l.code)
      if (!g) {
        const arts = db.articles.filter(a => a.code === l.code)
        const artWithPhoto = arts.find(a => a.photos?.length || a.photo)
        const photo = artWithPhoto ? (artWithPhoto.photos?.length ? artWithPhoto.photos[0] : artWithPhoto.photo) : null
        g = { code: l.code, name: l.name, photo, lines: [] }
        grouped.push(g)
      }
      g.lines.push(l)
    })
    const [y,m,d] = fecha.split('-')
    const fechaStr = `${d}/${m}/${y}`
    const totalUnidades = lines.reduce((s,l)=>s+l.qty,0)
    const rowsHtml = grouped.map(g => {
      const photoHtml = g.photo
        ? `<img src="${g.photo}" style="width:88px;height:88px;object-fit:cover;border-radius:6px;border:1px solid #ddd;">`
        : `<div style="width:88px;height:88px;border-radius:6px;border:1px solid #ddd;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:11px;text-align:center;">Sin foto</div>`
      const tallesHtml = g.lines.map(l =>
        `<tr><td style="padding:4px 14px 4px 0;font-size:13px;">${l.talle}</td><td style="padding:4px 14px 4px 0;font-size:13px;font-weight:700;">${l.qty}</td><td style="padding:4px 0;font-size:12px;color:#666;">${l.ubic||'—'}</td></tr>`
      ).join('')
      return `<div style="display:flex;gap:16px;border:1px solid #E4E4DE;border-radius:8px;padding:14px;margin-bottom:12px;break-inside:avoid;page-break-inside:avoid;">
        <div style="flex-shrink:0;">${photoHtml}</div>
        <div style="flex:1;">
          <div style="font-size:15px;font-weight:700;margin-bottom:2px;">${g.name}</div>
          <div style="font-size:11px;color:#999;margin-bottom:10px;">${g.code}</div>
          <table style="border-collapse:collapse;">
            <thead><tr>
              <th style="padding:0 14px 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Talle</th>
              <th style="padding:0 14px 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Cant.</th>
              <th style="padding:0 0 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Ubic.</th>
            </tr></thead>
            <tbody>${tallesHtml}</tbody>
          </table>
        </div>
      </div>`
    }).join('')
    const receptorExtra = receptor==='Deportes Anexos'&&disciplina ? ` &nbsp;·&nbsp; <b>Disciplina:</b> ${disciplina}` : ''
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Pedido de Entrega</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box;margin:0;padding:0;}body{font-family:Arial,sans-serif;color:#111;padding:24px;padding-bottom:80px;font-size:13px;}@media print{body{padding:12px;padding-bottom:80px;}}</style>
</head><body>
<div style="display:flex;align-items:center;justify-content:space-between;padding-bottom:14px;margin-bottom:20px;border-bottom:2px solid #111;">
  <div style="display:flex;align-items:center;gap:14px;">
    <img src="${window.location.origin}/escudo_blanco.png" style="height:64px;width:auto;" alt="CAP">
    <div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:20px;font-weight:700;letter-spacing:.06em;color:#111;text-transform:uppercase;line-height:1.1;-webkit-text-stroke:.4px #111;">CLUB ATLÉTICO PEÑAROL</div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.14em;color:#555;text-transform:uppercase;margin-top:5px;">Entregas de indumentaria</div>
    </div>
  </div>
  <div style="text-align:right;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:600;letter-spacing:.04em;color:#111;">Pedido de Entrega</div>
  </div>
</div>
<div style="display:flex;gap:28px;margin-bottom:18px;font-size:13px;flex-wrap:wrap;">
  <span><b>Fecha:</b> ${fechaStr}</span>
  <span><b>Para:</b> ${persona||'—'}</span>
  <span><b>Receptor:</b> ${receptor||'—'}${receptorExtra}</span>
  <span><b>Total:</b> ${totalUnidades} unidades</span>
</div>
${rowsHtml}
<div style="position:fixed;bottom:0;left:0;right:0;padding:14px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:36px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
  }

  const buildRemitoHtml = (lines, persona, receptor, disciplina, fecha, obs, paga, monto) => {
    const grouped = []
    lines.forEach(l => {
      let g = grouped.find(g => g.code === l.code)
      if (!g) {
        const arts = db.articles.filter(a => a.code === l.code)
        const artWithPhoto = arts.find(a => a.photos?.length || a.photo)
        const photo = artWithPhoto ? (artWithPhoto.photos?.length ? artWithPhoto.photos[0] : artWithPhoto.photo) : null
        g = { code: l.code, name: l.name, photo, lines: [] }
        grouped.push(g)
      }
      g.lines.push(l)
    })
    const totalUnidades = lines.reduce((s,l)=>s+l.qty,0)
    const receptorExtra = receptor==='Deportes Anexos'&&disciplina ? ` &nbsp;·&nbsp; <b>Disciplina:</b> ${disciplina}` : ''
    const rowsHtml = grouped.map(g => {
      const photoHtml = g.photo
        ? `<img src="${g.photo}" style="width:88px;height:88px;object-fit:cover;border-radius:6px;border:1px solid #ddd;">`
        : `<div style="width:88px;height:88px;border-radius:6px;border:1px solid #ddd;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:11px;text-align:center;">Sin foto</div>`
      const tallesHtml = g.lines.map(l =>
        `<tr><td style="padding:4px 14px 4px 0;font-size:13px;">${l.talle}</td><td style="padding:4px 0;font-size:13px;font-weight:700;">${l.qty}</td></tr>`
      ).join('')
      return `<div style="display:flex;gap:16px;border:1px solid #E4E4DE;border-radius:8px;padding:14px;margin-bottom:12px;break-inside:avoid;page-break-inside:avoid;">
        <div style="flex-shrink:0;">${photoHtml}</div>
        <div style="flex:1;">
          <div style="font-size:15px;font-weight:700;margin-bottom:2px;">${g.name.replace(/\s+\d{4}(\/\d{2,4})?$/, '')}</div>
          <div style="font-size:11px;color:#999;margin-bottom:10px;">${g.code}</div>
          <table style="border-collapse:collapse;">
            <thead><tr>
              <th style="padding:0 14px 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Talle</th>
              <th style="padding:0 0 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Cant.</th>
            </tr></thead>
            <tbody>${tallesHtml}</tbody>
          </table>
        </div>
      </div>`
    }).join('')
    const montoHtml = paga==='si'&&monto>0
      ? `<div style="margin:12px 0;padding:10px 14px;background:#f0faf4;border:1px solid #b6e4c8;border-radius:6px;display:flex;justify-content:space-between;align-items:center;">
          <span style="font-weight:700;color:#1a5c33;">Total a cobrar</span>
          <span style="font-weight:800;color:#1a5c33;font-size:15px;">$ ${monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
        </div>` : ''
    const obsHtml = obs ? `<span><b>Obs:</b> ${obs}</span>` : ''
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>INDUMENTARIA CLUB ATLETICO PEÑAROL</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box;margin:0;padding:0;}body{font-family:Arial,sans-serif;color:#111;padding:24px;padding-bottom:80px;font-size:13px;}
.no-print{text-align:right;margin-bottom:16px;}
.no-print button{background:#121212;color:#f2cb12;border:none;padding:9px 22px;border-radius:6px;font-size:13px;font-weight:700;cursor:pointer;}
@media print{.no-print{display:none;}body{padding:12px;padding-bottom:80px;}}</style>
</head><body>
<div class="no-print"><button onclick="window.print()">Imprimir / Guardar PDF</button></div>
<div style="display:flex;align-items:center;justify-content:space-between;padding-bottom:14px;margin-bottom:20px;border-bottom:2px solid #111;">
  <div style="display:flex;align-items:center;gap:14px;">
    <img src="${window.location.origin}/escudo_blanco.png" style="height:64px;width:auto;" alt="CAP">
    <div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:20px;font-weight:700;letter-spacing:.06em;color:#111;text-transform:uppercase;line-height:1.1;-webkit-text-stroke:.4px #111;">CLUB ATLÉTICO PEÑAROL</div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.14em;color:#555;text-transform:uppercase;margin-top:5px;">Entregas de indumentaria</div>
    </div>
  </div>
  <div style="text-align:right;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:600;letter-spacing:.04em;color:#111;">Remito de Entrega</div>
  </div>
</div>
<div style="display:flex;gap:28px;margin-bottom:18px;font-size:13px;flex-wrap:wrap;">
  <span><b>Fecha:</b> ${fecha}</span>
  <span><b>Para:</b> ${persona||'—'}</span>
  <span><b>Receptor:</b> ${receptor||'—'}${receptorExtra}</span>
  <span><b>Total:</b> ${totalUnidades} unidades</span>
  ${obsHtml}
</div>
${rowsHtml}
${montoHtml}
<div style="position:fixed;bottom:0;left:0;right:0;padding:14px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:36px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
  }

  const buildRemitoCombinadoHtml = (deliveries) => {
    const grouped = []
    deliveries.forEach(d => {
      ;(d.lines||[]).forEach(l => {
        let g = grouped.find(g => g.code === l.code && g.talle === l.talle)
        if (!g) {
          const arts = db.articles.filter(a => a.code === l.code)
          const artWithPhoto = arts.find(a => a.photos?.length || a.photo)
          const photo = artWithPhoto ? (artWithPhoto.photos?.length ? artWithPhoto.photos[0] : artWithPhoto.photo) : null
          g = { code: l.code, name: l.name, talle: l.talle, photo, qty: 0 }
          grouped.push(g)
        }
        g.qty += l.qty
      })
    })
    // Re-group by article (merge talles)
    const byArticle = []
    grouped.forEach(g => {
      let a = byArticle.find(a => a.code === g.code)
      if (!a) { a = { code: g.code, name: g.name, photo: g.photo, lines: [] }; byArticle.push(a) }
      a.lines.push({ talle: g.talle, qty: g.qty })
    })
    const personas = [...new Set(deliveries.map(d => d.persona).filter(Boolean))]
    const receptor = deliveries[0]?.receptor || '—'
    const disciplina = deliveries[0]?.disciplina
    const receptorExtra = receptor==='Deportes Anexos'&&disciplina ? ` &nbsp;·&nbsp; <b>Disciplina:</b> ${disciplina}` : ''
    const fechas = [...new Set(deliveries.map(d => d.fecha).filter(Boolean))].sort()
    const fechaStr = fechas.length === 1 ? fechas[0] : `${fechas[0]} — ${fechas[fechas.length-1]}`
    const totalUnidades = grouped.reduce((s,g)=>s+g.qty,0)
    const rowsHtml = byArticle.map(a => {
      const photoHtml = a.photo
        ? `<img src="${a.photo}" style="width:88px;height:88px;object-fit:cover;border-radius:6px;border:1px solid #ddd;">`
        : `<div style="width:88px;height:88px;border-radius:6px;border:1px solid #ddd;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:11px;text-align:center;">Sin foto</div>`
      const tallesHtml = a.lines.map(l =>
        `<tr><td style="padding:4px 14px 4px 0;font-size:13px;">${l.talle}</td><td style="padding:4px 0;font-size:13px;font-weight:700;">${l.qty}</td></tr>`
      ).join('')
      return `<div style="display:flex;gap:16px;border:1px solid #E4E4DE;border-radius:8px;padding:14px;margin-bottom:12px;break-inside:avoid;page-break-inside:avoid;">
        <div style="flex-shrink:0;">${photoHtml}</div>
        <div style="flex:1;">
          <div style="font-size:15px;font-weight:700;margin-bottom:2px;">${a.name.replace(/\s+\d{4}(\/\d{2,4})?$/, '')}</div>
          <div style="font-size:11px;color:#999;margin-bottom:10px;">${a.code}</div>
          <table style="border-collapse:collapse;">
            <thead><tr>
              <th style="padding:0 14px 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Talle</th>
              <th style="padding:0 0 6px 0;font-size:11px;color:#888;text-align:left;font-weight:600;text-transform:uppercase;">Cant.</th>
            </tr></thead>
            <tbody>${tallesHtml}</tbody>
          </table>
        </div>
      </div>`
    }).join('')
    const personasHtml = personas.length > 1
      ? `<div style="margin-bottom:12px;padding:8px 14px;background:#fffbea;border:1px solid #ffe066;border-radius:6px;font-size:12px;">
          <b>Integrantes:</b> ${personas.join(', ')}
        </div>`
      : ''
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>INDUMENTARIA CLUB ATLETICO PEÑAROL</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box;margin:0;padding:0;}body{font-family:Arial,sans-serif;color:#111;padding:24px;padding-bottom:80px;font-size:13px;}
.no-print{text-align:right;margin-bottom:16px;}
.no-print button{background:#121212;color:#f2cb12;border:none;padding:9px 22px;border-radius:6px;font-size:13px;font-weight:700;cursor:pointer;}
@media print{.no-print{display:none;}body{padding:12px;padding-bottom:80px;}}</style>
</head><body>
<div class="no-print"><button onclick="window.print()">Imprimir / Guardar PDF</button></div>
<div style="display:flex;align-items:center;justify-content:space-between;padding-bottom:14px;margin-bottom:20px;border-bottom:2px solid #111;">
  <div style="display:flex;align-items:center;gap:14px;">
    <img src="${window.location.origin}/escudo_blanco.png" style="height:64px;width:auto;" alt="CAP">
    <div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:20px;font-weight:700;letter-spacing:.06em;color:#111;text-transform:uppercase;line-height:1.1;-webkit-text-stroke:.4px #111;">CLUB ATLÉTICO PEÑAROL</div>
      <div style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.14em;color:#555;text-transform:uppercase;margin-top:5px;">Entregas de indumentaria</div>
    </div>
  </div>
  <div style="text-align:right;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:600;letter-spacing:.04em;color:#111;">Remito de Entrega</div>
  </div>
</div>
<div style="display:flex;gap:28px;margin-bottom:14px;font-size:13px;flex-wrap:wrap;">
  <span><b>Fecha:</b> ${fechaStr}</span>
  <span><b>Para:</b> ${personas.length===1?personas[0]:'Varias entregas'}</span>
  <span><b>Receptor:</b> ${receptor}${receptorExtra}</span>
  <span><b>Total:</b> ${totalUnidades} unidades</span>
</div>
${personasHtml}
${rowsHtml}
<div style="position:fixed;bottom:0;left:0;right:0;padding:14px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:36px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
  }

  const openPrintWindow = (html) => {
    const w = window.open('', '_blank', 'width=860,height=720')
    if (!w) { showToast('Permitir ventanas emergentes para imprimir.'); return }
    w.document.write(html)
    w.document.close()
    setTimeout(() => { w.focus(); w.print() }, 500)
  }

  const buildReporteArticuloHtml = (filterCode = null) => {
    const canVerMonto = currentUser?.role !== 'admin-palacio'
    const statusLabel = st => st==='aceptado'?'Confirmada':st==='pendiente'?'Pendiente conf.':st==='pendiente_separar'?'Pendiente separar':st==='devuelto'?'Devuelta':st||''
    const byCode = {}
    ;(db.deliveries||[]).forEach(d => {
      ;(d.lines||[]).forEach(l => {
        if (!byCode[l.code]) {
          const arts = db.articles.filter(a => a.code === l.code)
          const artWithPhoto = arts.find(a => a.photos?.length || a.photo)
          const photo = artWithPhoto ? (artWithPhoto.photos?.length ? artWithPhoto.photos[0] : artWithPhoto.photo) : null
          byCode[l.code] = { name: arts[0]?.name || l.code, code: l.code, photo, rows: [] }
        }
        byCode[l.code].rows.push({
          deliveryId: d.id, talle: l.talle, qty: l.qty,
          receptor: d.receptor + (d.disciplina ? ' · '+d.disciplina : ''),
          persona: d.persona, fecha: d.fecha, estado: statusLabel(d.status),
          monto: canVerMonto && d.paga==='si' && d.monto>0 ? d.monto : null,
        })
      })
    })
    const articles = Object.values(byCode)
      .filter(a => !filterCode || String(a.code) === String(filterCode))
      .sort((a,b) => a.name.localeCompare(b.name,'es'))
    const totalUnidadesGlobal = articles.reduce((s,a)=>s+a.rows.reduce((x,r)=>x+r.qty,0),0)
    const talleTotals = {}
    articles.forEach(a => a.rows.forEach(r => { talleTotals[r.talle] = (talleTotals[r.talle]||0) + r.qty }))
    const talleRowsGlobal = TALLE_ORDER.filter(t => talleTotals[t]).map(t => ({talle:t, qty: talleTotals[t]}))
      .concat(Object.keys(talleTotals).filter(t => !TALLE_ORDER.includes(t)).map(t => ({talle:t, qty:talleTotals[t]})))

    const articlesHtml = articles.map(a => {
      const photoHtml = a.photo
        ? `<img src="${a.photo}" style="width:72px;height:72px;object-fit:cover;border-radius:6px;border:1px solid #ddd;flex-shrink:0;">`
        : `<div style="width:72px;height:72px;border-radius:6px;border:1px solid #ddd;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:10px;text-align:center;flex-shrink:0;">Sin foto</div>`
      const groups = {}
      a.rows.forEach(r => {
        const key = `${r.persona}||${r.fecha}||${r.receptor}`
        if (!groups[key]) groups[key] = { persona:r.persona, fecha:r.fecha, receptor:r.receptor, talles:{}, monto:0, _seen:new Set() }
        groups[key].talles[r.talle] = (groups[key].talles[r.talle]||0) + r.qty
        if (!groups[key]._seen.has(r.deliveryId)) { groups[key].monto += r.monto||0; groups[key]._seen.add(r.deliveryId) }
      })
      const groupList = Object.values(groups).sort((x,y)=> x.fecha.localeCompare(y.fecha) || x.persona.localeCompare(y.persona,'es'))
        .map(g => ({...g, lines: TALLE_ORDER.filter(t=>g.talles[t]).map(t=>({talle:t,qty:g.talles[t]})).concat(Object.keys(g.talles).filter(t=>!TALLE_ORDER.includes(t)).map(t=>({talle:t,qty:g.talles[t]})))}))
      const totalArticulo = groupList.reduce((s,g)=>s+g.lines.reduce((x,l)=>x+l.qty,0),0)
      // Cada grupo (persona+fecha+receptor) se renderiza como un <div> propio (no filas de <table> con rowspan):
      // Chrome no respeta page-break-inside:avoid sobre grupos de filas con rowspan y termina cortando la
      // última línea de datos de la página para poder ubicar el logo del pie. Con divs sí lo respeta.
      const rowsHtml = groupList.map((g,i) => {
        const bg = i%2===0 ? '#ffffff' : '#f2f2f2'
        const talleLinesHtml = g.lines.map(l =>
          `<div style="display:flex;justify-content:space-between;gap:8px;padding:1px 0;"><span style="font-weight:700;letter-spacing:.03em;">${l.talle}</span><span>${l.qty}</span></div>`
        ).join('')
        const montoCell = canVerMonto
          ? `<div style="width:110px;flex-shrink:0;text-align:right;font-family:'Courier New',monospace;font-size:12px;padding:6px 12px;">${g.monto>0?'$ '+g.monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2}):'—'}</div>`
          : ''
        return `<div style="display:flex;background:${bg};border-top:1px solid #ebe9d8;break-inside:avoid;page-break-inside:avoid;">
          <div style="width:90px;flex-shrink:0;padding:6px 12px;white-space:nowrap;color:#555;font-size:11px;">${g.fecha}</div>
          <div style="flex:1;padding:6px 12px;font-weight:700;color:#111;">${g.persona}</div>
          <div style="width:130px;flex-shrink:0;padding:6px 12px;color:#444;">${g.receptor}</div>
          <div style="width:110px;flex-shrink:0;padding:6px 8px;">${talleLinesHtml}</div>
          <div style="width:62px;flex-shrink:0;text-align:center;font-family:'Oswald',Arial,sans-serif;font-weight:700;font-size:16px;color:#1a1a1a;padding:6px 8px;">${g.lines.reduce((s,l)=>s+l.qty,0)}</div>
          ${montoCell}
        </div>`
      }).join('')
      return `<div style="border:1px solid #ddd;border-top:3px solid #f2cb12;border-radius:8px;margin-bottom:20px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.08);">
        <div style="display:flex;gap:14px;align-items:center;justify-content:space-between;padding:12px 16px;background:#1a1a1a;">
          <div style="display:flex;gap:14px;align-items:center;">
            ${photoHtml}
            <div>
              <div style="font-family:'Oswald',Arial,sans-serif;font-size:16px;font-weight:700;color:#f2cb12;letter-spacing:.04em;">${a.name}</div>
              <div style="font-size:11px;color:#888;margin-top:3px;letter-spacing:.06em;">${a.code}</div>
            </div>
          </div>
          <div style="text-align:right;flex-shrink:0;">
            <div style="font-family:'Oswald',Arial,sans-serif;font-size:28px;font-weight:700;color:#f2cb12;line-height:1;">${totalArticulo}</div>
            <div style="font-size:10px;color:#888;letter-spacing:.08em;text-transform:uppercase;margin-top:2px;">unidades</div>
          </div>
        </div>
        <div style="display:flex;background:#f5f5f0;border-bottom:2px solid #e0e0d8;">
          <div style="width:90px;flex-shrink:0;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;">FECHA</div>
          <div style="flex:1;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;">PERSONA</div>
          <div style="width:130px;flex-shrink:0;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;">GRUPO</div>
          <div style="width:110px;flex-shrink:0;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 8px;">TALLE / CANT.</div>
          <div style="width:62px;flex-shrink:0;text-align:center;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 8px;">TOTAL</div>
          ${canVerMonto ? `<div style="width:110px;flex-shrink:0;text-align:right;font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;">MONTO</div>` : ''}
        </div>
        ${rowsHtml}
      </div>`
    }).join('')

    const fechaHoy = new Date().toLocaleDateString('es-UY')
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Reporte de Entregas por Artículo</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
body{font-family:Arial,sans-serif;color:#111;background:#f7f7f5;padding:28px 32px 90px;font-size:12px;}
.no-print{text-align:right;margin-bottom:20px;}
.no-print button{background:#1a1a1a;color:#f2cb12;border:none;padding:10px 24px;border-radius:6px;font-size:13px;font-weight:700;cursor:pointer;letter-spacing:.04em;}
.no-print button:hover{background:#333;}
@media print{
  .no-print{display:none;}
  .footer-fixed{display:none;}
  body{background:#f7f7f5;padding:14px 18px 20px;}
}
</style>
</head><body>
<div class="no-print"><button onclick="window.print()">Imprimir / Guardar PDF</button></div>
<div style="background:#1a1a1a;border-radius:10px;padding:18px 22px;margin-bottom:24px;display:flex;align-items:center;justify-content:center;gap:16px;">
  <img src="${window.location.origin}/escudo_blanco.png" style="height:56px;width:auto;" alt="CAP">
  <div style="text-align:center;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:700;letter-spacing:.07em;color:#fff;text-transform:uppercase;line-height:1.1;">CLUB ATLÉTICO PEÑAROL</div>
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.16em;color:#999;text-transform:uppercase;margin-top:5px;">Reporte de Entregas por Artículo</div>
    <div style="font-size:10px;color:#666;margin-top:6px;">${fechaHoy} · ${articles.length} artículos</div>
  </div>
</div>
${articlesHtml}
<div style="border:1px solid #ddd;border-top:3px solid #f2cb12;border-radius:8px;margin-bottom:20px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.08);break-inside:avoid;page-break-inside:avoid;">
  <div style="background:#1a1a1a;padding:12px 20px;display:flex;align-items:center;justify-content:space-between;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:15px;font-weight:700;color:#f2cb12;letter-spacing:.06em;text-transform:uppercase;">Total de Entregas</div>
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:22px;font-weight:700;color:#f2cb12;">${totalUnidadesGlobal} <span style="font-size:11px;font-weight:400;color:#888;letter-spacing:.08em;text-transform:uppercase;">unidades</span></div>
  </div>
  <table style="width:100%;border-collapse:collapse;font-size:13px;">
    <thead>
      <tr style="background:#f5f5f0;">
        <th style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:600;letter-spacing:.08em;color:#888;padding:7px 20px;text-align:left;border-bottom:2px solid #e0e0d8;">TALLE</th>
        <th style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:600;letter-spacing:.08em;color:#888;padding:7px 20px;text-align:right;border-bottom:2px solid #e0e0d8;">CANTIDAD</th>
      </tr>
    </thead>
    <tbody>
      ${talleRowsGlobal.map((r,i) => `<tr style="background:${i%2===0?'#fff':'#f2f2f2'};">
        <td style="font-weight:700;padding:7px 20px;letter-spacing:.05em;">${r.talle}</td>
        <td style="font-family:'Oswald',Arial,sans-serif;font-size:15px;font-weight:700;padding:7px 20px;text-align:right;">${r.qty}</td>
      </tr>`).join('')}
    </tbody>
  </table>
</div>
<div class="footer-fixed" style="position:fixed;bottom:0;left:0;right:0;padding:12px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:32px;width:auto;" alt="Club Atlético Peñarol">
</div>
<div style="margin-top:24px;padding-top:14px;border-top:1px solid #ddd;display:flex;justify-content:center;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:32px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
  }

  const exportEntregasPorArticuloExcel = async () => {
    const canVerMonto = currentUser?.role !== 'admin-palacio'
    const DARK = {type:'pattern',pattern:'solid',fgColor:{argb:'FF1A1A1A'}}
    const GRAY = {type:'pattern',pattern:'solid',fgColor:{argb:'FFF0F0EC'}}
    const WHITE = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFFFFF'}}
    const F_NORM = {name:'Calibri',size:11}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_YWHI = {name:'Calibri',size:11,bold:true,color:{argb:'FFFFF2CB'}}
    const F_GRAYHEAD = {name:'Calibri',size:10,bold:true,color:{argb:'FF5A5A52'}}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const s = (cell, fill, font, align) => { cell.fill=fill; cell.font=font||F_NORM; cell.border=BORDER; cell.alignment={vertical:'middle',...(align||{})} }
    const baseCols = [
      {header:'TALLE',key:'talle',width:10},
      {header:'CANTIDAD',key:'cantidad',width:12},
      {header:'RECEPTOR',key:'receptor',width:26},
      {header:'PERSONA',key:'persona',width:28},
      {header:'FECHA',key:'fecha',width:14},
      {header:'ESTADO',key:'estado',width:20},
    ]
    const montoCols = canVerMonto ? [{header:'PAGA',key:'paga',width:10},{header:'MONTO',key:'monto',width:14}] : []
    const cols = [...baseCols, ...montoCols]
    const numCols = cols.length
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Entregas por Artículo')
    ws.columns = cols.map(c => ({key:c.key, width:c.width}))
    const statusLabel = st => st==='aceptado'?'Confirmada':st==='pendiente'?'Pendiente conf.':st==='pendiente_separar'?'Pendiente separar':st==='devuelto'?'Devuelta':st||''
    const byCode = {}
    ;(db.deliveries||[]).forEach(d => {
      ;(d.lines||[]).forEach(l => {
        if (!byCode[l.code]) byCode[l.code] = { name: db.articles.find(a=>a.code===l.code)?.name || l.code, code: l.code, rows: [] }
        byCode[l.code].rows.push({
          talle: l.talle, cantidad: l.qty,
          receptor: d.receptor + (d.disciplina ? ' — '+d.disciplina : ''),
          persona: d.persona, fecha: d.fecha, estado: statusLabel(d.status),
          paga: canVerMonto ? (d.receptor==='Protocolo' ? (d.paga==='si'?'Sí':d.paga==='no'?'No':'—') : '—') : undefined,
          monto: canVerMonto ? (d.paga==='si' && d.monto>0 ? d.monto : null) : undefined,
        })
      })
    })
    const articles = Object.values(byCode).sort((a,b)=>a.name.localeCompare(b.name,'es'))
    let row = 1
    articles.forEach((a, ai) => {
      ws.mergeCells(row,1,row,numCols)
      const title = ws.getRow(row).getCell(1)
      title.value = `ENTREGAS DE: ${a.name} (${a.code})`
      title.fill = DARK; title.font = {name:'Calibri',size:12,bold:true,color:{argb:'FFFFF2CB'}}; title.border = BORDER
      title.alignment = {horizontal:'center',vertical:'middle'}
      ws.getRow(row).height = 22
      row++
      const headerRow = ws.getRow(row)
      cols.forEach((c, i) => { s(headerRow.getCell(i+1), GRAY, F_GRAYHEAD, {horizontal:'center'}); headerRow.getCell(i+1).value = c.header })
      headerRow.height = 16
      row++
      const rows = a.rows.slice().sort((x,y) => x.fecha.localeCompare(y.fecha))
      rows.forEach((r, i) => {
        const excelRow = ws.getRow(row)
        const fill = i%2===0 ? WHITE : GRAY
        cols.forEach((c, ci) => {
          const cell = excelRow.getCell(ci+1)
          if (c.key === 'monto') { cell.value = r.monto || null; if (r.monto) cell.numFmt = '#,##0' }
          else cell.value = r[c.key]
          s(cell, fill, c.key==='cantidad' ? F_BOLD : F_NORM, c.key==='cantidad' ? {horizontal:'center'} : {})
        })
        excelRow.height = 15
        row++
      })
      ws.mergeCells(row,1,row,1)
      const subtotalRow = ws.getRow(row)
      s(subtotalRow.getCell(1), DARK, F_YWHI, {horizontal:'left'})
      subtotalRow.getCell(1).value = 'SUBTOTAL'
      s(subtotalRow.getCell(2), DARK, F_YWHI, {horizontal:'center'})
      subtotalRow.getCell(2).value = rows.reduce((s2,r)=>s2+r.cantidad,0)
      for (let c=3; c<=numCols; c++) s(subtotalRow.getCell(c), DARK, F_YWHI)
      subtotalRow.height = 16
      row++
      if (ai < articles.length-1) row++
    })
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download='entregas-por-articulo.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }

  const printPedido = () => {
    if (!nd.persona.trim()) { showToast('Ingresá el nombre del integrante.'); return }
    if (!nd.receptor) { showToast('Elegí un grupo / plantel.'); return }
    if (nd.receptor === 'Deportes Anexos' && !nd.disciplina.trim()) { showToast('Ingresá la disciplina.'); return }
    if (nd.lines.length === 0) { showToast('Agregá al menos un artículo.'); return }
    const fecha = nd.fecha || today()
    const persona = nd.persona.trim()
    const lines = [...nd.lines]
    let newDbState = null
    setDb(s => {
      const articles = s.articles.map(a => ({...a, sizes: a.sizes.map(z => ({...z}))}))
      const movimientos = [...s.movimientos]
      let mid = s.nextMov
      lines.forEach(l => {
        const a = l.ubic
          ? articles.find(x => x.code === l.code && x.ubic === l.ubic)
          : articles.find(x => x.code === l.code && x.sizes.some(sz => sz.talle === l.talle))
        const z = a && a.sizes.find(x => x.talle === l.talle)
        if (z) z.qty = Math.max(0, z.qty - l.qty)
        movimientos.unshift({id:mid++, code:l.code, name:a?.name||l.code, tipo:'salida', fecha, talle:l.talle, qty:l.qty,
          detalle:'Entrega a '+persona+' ('+nd.receptor+(nd.disciplina?' - '+nd.disciplina:'')+')', delId:s.nextDel, creadoPor:currentUser?.displayName||session})
      })
      const deliveries = [{
        id: s.nextDel, fecha, persona, receptor: nd.receptor,
        disciplina: nd.receptor==='Deportes Anexos' ? nd.disciplina.trim() : undefined,
        paga: nd.receptor==='Protocolo' ? nd.paga : null, monto: null,
        estampados: nd.receptor==='Protocolo' && nd.paga==='si' ? nd.estampados : [],
        obs: nd.obs?.trim()||undefined, lines, toUser: nd.toUser||null,
        status: 'pendiente_separar', confirmedAt: null, creadoPor: currentUser?.displayName||session, creadoPorEmail: session
      }, ...s.deliveries]
      const r = {...s, articles, movimientos, deliveries, nextDel:s.nextDel+1, nextMov:mid}
      newDbState = r; return r
    })
    if (newDbState) saveToSupabase(newDbState)
    closeModal()
    showToast('Pedido guardado. Stock reservado.')
    openPrintWindow(buildPedidoHtml(lines, persona, nd.receptor, nd.disciplina, fecha))
  }

  const confirmarSeparar = (delId) => {
    let newDbState = null
    let delSnapshot = null
    setDb(s => {
      const del = s.deliveries.find(d => d.id === delId)
      if (!del) return s
      delSnapshot = del
      const hasUser = !!del.toUser
      const newStatus = hasUser ? 'pendiente' : 'aceptado'
      const confirmedAt = hasUser ? null : today()
      let updMonto = del.monto
      if (del.paga === 'si' && del.receptor === 'Protocolo') {
        const base = del.lines.reduce((sum,l) => { const art = s.articles.find(a=>a.code===l.code); return sum+(art?.precio||0)*l.qty }, 0) * 0.5
        const totalQty = del.lines.reduce((sum,l) => sum+l.qty, 0)
        const estCosto = (del.estampados||[]).reduce((sum,e) => sum + String(e.numero||'').replace(/\D/g,'').length*180 + (e.nombre?200:0), 0)
        updMonto = base + estCosto
      }
      const deliveries = s.deliveries.map(d => d.id === delId ? {...d, status:newStatus, confirmedAt, monto:updMonto} : d)
      const r = {...s, deliveries}
      newDbState = r; return r
    })
    if (newDbState) saveToSupabase(newDbState)
    if (delSnapshot?.toUser) {
      const recipient = db.users.find(u => u.username === delSnapshot.toUser)
      const recipientEmail = recipient?.email || (recipient?.username?.includes('@') ? recipient?.username : null)
      if (recipientEmail) {
        avisar('/api/send-email', {
            to: recipientEmail,
            displayName: recipient.displayName || recipient.username,
            lines: delSnapshot.lines,
            delId,
          })
        .then(r => r.json())
        .then(d => { if (d.ok) showToast('Email enviado a ' + recipientEmail); else showToast('Error al enviar email.') })
        .catch(() => showToast('No se pudo conectar con el servidor de email.'))
      }
    }
    setSelectedDeliveryId(null)
    showToast('Entrega confirmada.')
  }

  const confirmarDevolucionUsado = () => {
    const { delivery: del, selectedLines, lineQtys, ubicacion } = devModal
    if (!del || !ubicacion) return
    const lineasADevolver = selectedLines.map(i => ({ line: del.lines[i], lineIdx: i, qty: parseInt(lineQtys[i]||0,10) })).filter(({line,qty}) => line && qty > 0)
    if (!lineasADevolver.length) return
    let newDbState = null
    const fecha = today()
    setDb(s => {
      let articles = s.articles.map(a => ({...a, sizes: a.sizes.map(z => ({...z}))}))
      const movimientos = [...s.movimientos]
      let nextId = s.nextId
      let mid = s.nextMov
      lineasADevolver.forEach(({ line: l, qty }) => {
        const usCode = l.code + 'US'
        const origArt = s.articles.find(a => a.code === l.code)
        const usName = (origArt?.name || l.name || l.code) + ' Usado'
        const usCat = origArt?.cat || 'Entrenamiento'
        const usPrecio = origArt?.precio || 0
        const existing = articles.find(a => a.code === usCode && a.ubic === ubicacion)
        if (!existing) {
          articles.push({ id: nextId++, code: usCode, name: usName, cat: usCat, precio: usPrecio, ubic: ubicacion, sizes: [{talle: l.talle, qty, min: 0}], photos: [] })
        } else {
          articles = articles.map(a => {
            if (a.code !== usCode || a.ubic !== ubicacion) return a
            const sz = a.sizes.find(z => z.talle === l.talle)
            if (sz) return {...a, sizes: a.sizes.map(z => z.talle === l.talle ? {...z, qty: z.qty + qty} : z)}
            return {...a, sizes: [...a.sizes, {talle: l.talle, qty, min: 0}]}
          })
        }
        movimientos.unshift({id: mid++, code: usCode, name: usName, tipo: 'entrada', fecha, talle: l.talle, qty, detalle: 'Devolución de ' + del.persona + ' (' + del.receptor + ') — ingresa como usado', creadoPor: currentUser?.displayName || session})
      })
      // Registrar devolución en la entrega original
      const nuevasDev = lineasADevolver.map(({line:l, lineIdx, qty}) => ({lineIdx, code: l.code, talle: l.talle, qty, fecha, ubicacion}))
      const deliveries = s.deliveries.map(d => {
        if (d.id !== del.id) return d
        return {...d, devoluciones: [...(d.devoluciones||[]), ...nuevasDev]}
      })
      const r = {...s, articles, movimientos, deliveries, nextId, nextMov: mid}
      newDbState = r; return r
    })
    if (newDbState) saveToSupabase(newDbState)
    setDevModal(null)
    setSelectedDeliveryId(null)
    showToast('Devolución registrada. Artículos ingresados como usados.')
  }

  const migrarStockPendientes = () => {
    let newDbState = null
    setDb(s => {
      const sinMovimiento = s.deliveries.filter(d =>
        d.status === 'pendiente_separar' &&
        !s.movimientos.some(m => m.delId === d.id)
      )
      if (sinMovimiento.length === 0) return s
      const articles = s.articles.map(a => ({...a, sizes: a.sizes.map(z => ({...z}))}))
      const movimientos = [...s.movimientos]
      let mid = s.nextMov
      sinMovimiento.forEach(del => {
        const fecha = del.fecha || today()
        del.lines.forEach(l => {
          const a = l.ubic
            ? articles.find(x => x.code === l.code && x.ubic === l.ubic)
            : articles.find(x => x.code === l.code && x.sizes.some(sz => sz.talle === l.talle))
          const z = a && a.sizes.find(x => x.talle === l.talle)
          if (z) z.qty = Math.max(0, z.qty - l.qty)
          movimientos.unshift({id:mid++, code:l.code, name:a?.name||l.code, tipo:'salida', fecha, talle:l.talle, qty:l.qty,
            detalle:'Entrega a '+del.persona+' ('+del.receptor+(del.disciplina?' - '+del.disciplina:'')+')', delId:del.id, creadoPor:del.creadoPor||session})
        })
      })
      const r = {...s, articles, movimientos, nextMov:mid}
      newDbState = r; return r
    })
    if (newDbState) saveToSupabase(newDbState)
    showToast('Stock actualizado para pedidos pendientes.')
  }

  const ndConfirm = () => {
    const esDev = nd.mode === 'devolucion'
    if(!nd.persona.trim()) { showToast('Ingresá el nombre del integrante.'); return }
    if(!nd.receptor) { showToast('Elegí un grupo / plantel.'); return }
    if(nd.receptor === 'Deportes Anexos' && !nd.disciplina.trim()) { showToast('Ingresá la disciplina.'); return }
    if(nd.lines.length === 0) { showToast('Agregá al menos un artículo.'); return }
    let newDbState = null
    setDb(s => {
      const articles = s.articles.map(a => ({...a, sizes: a.sizes.map(z => ({...z}))}))
      const movimientos = [...s.movimientos]
      let mid = s.nextMov
      const fecha = nd.fecha || today()
      nd.lines.forEach(l => {
        // Find the entry at the specific location (ubic), fallback to first with the talle
        const a = l.ubic
          ? articles.find(x => x.code === l.code && x.ubic === l.ubic)
          : articles.find(x => x.code === l.code && x.sizes.some(sz => sz.talle === l.talle))
        const z = a && a.sizes.find(x => x.talle === l.talle)
        if(z) z.qty = esDev ? z.qty + l.qty : Math.max(0, z.qty - l.qty)
        if(esDev) {
          movimientos.unshift({id:mid++, code:l.code, name:a?.name||l.code, tipo:'entrada', fecha, talle:l.talle, qty:l.qty, detalle:'Devolución de '+nd.persona+' ('+nd.receptor+')', creadoPor:currentUser?.displayName||session})
        } else {
          movimientos.unshift({id:mid++, code:l.code, name:a?.name||l.code, tipo:'salida', fecha, talle:l.talle, qty:l.qty, detalle:'Entrega a '+nd.persona+' ('+nd.receptor+(nd.disciplina?' - '+nd.disciplina:'')+')', delId:s.nextDel, creadoPor:currentUser?.displayName||session})
        }
      })
      const activeArticles = removeZeroStock(articles)
      if(esDev) { const r = { ...s, articles:activeArticles, movimientos, modal:null, nextMov:mid }; newDbState = r; return r }
      const toUser = nd.toUser || null
      const status = toUser ? 'pendiente' : 'aceptado'
      const confirmedAt = toUser ? null : fecha
      const deliveries = [{id:s.nextDel, fecha, persona:nd.persona.trim(), receptor:nd.receptor, disciplina:nd.receptor==='Deportes Anexos'?nd.disciplina.trim():undefined, paga:nd.receptor==='Protocolo'?nd.paga:null, monto:nd.receptor==='Protocolo'&&nd.paga==='si'?ndMonto:null, estampados:nd.receptor==='Protocolo'&&nd.paga==='si'?nd.estampados:[], estampadoCosto:nd.receptor==='Protocolo'&&nd.paga==='si'?ndEstampado:0, obs:nd.obs?.trim()||undefined, tipo:'entrega', lines:[...nd.lines], toUser, status, confirmedAt, creadoPor:currentUser?.displayName||session, creadoPorEmail:session}, ...s.deliveries]
      const r = { ...s, articles:activeArticles, movimientos, deliveries, nextDel:s.nextDel+1, nextMov:mid }
      newDbState = r; return r
    })
    // Guardar inmediatamente en Supabase sin esperar el debounce de 800ms
    if (newDbState) saveToSupabase(newDbState)
    // Enviar email de notificación si la entrega va a un usuario específico
    if (nd.toUser && nd.mode !== 'devolucion') {
      const recipient = db.users.find(u => u.username === nd.toUser)
      const recipientEmail = recipient?.email || (recipient?.username?.includes('@') ? recipient?.username : null)
      if (recipientEmail) {
        avisar('/api/send-email', {
            to: recipientEmail,
            displayName: recipient.displayName || recipient.username,
            lines: nd.lines,
            delId: db.nextDel,
          })
        .then(r => r.json())
        .then(d => { if (d.ok) { showToast('Email de notificación enviado a ' + recipientEmail) } else { showToast('Error al enviar email: ' + (d.error || 'error desconocido')) } })
        .catch(() => showToast('No se pudo conectar con el servidor de email.'))
      }
    }
    setModal(null)
    setView(nd.mode === 'devolucion' ? 'inventario' : 'entregas')
    showToast(nd.mode === 'devolucion' ? 'Devolución registrada y stock actualizado.' : 'Entrega registrada y stock actualizado.')
  }

  // ---- Nuevo artículo ----
  const openArticulo = () => { setNa({ code:'', name:'', cat:'Entrenamiento', tipo:'adulto', precio:'', detalle:'', tallesArr:[], tallesMins:{}, tallesQty:{}, estante:'1', altura:'A', photos:[] }); setModal('articulo') }

  const naToggleTalle = (t) => {
    setNa(p => {
      const arr = p.tallesArr, mins = {...p.tallesMins}, qtys = {...p.tallesQty}
      if(t === 'Único') {
        if(arr.includes('Único')) return {...p, tallesArr:[], tallesMins:{}, tallesQty:{}}
        return {...p, tallesArr:['Único'], tallesMins:{}, tallesQty:{}}
      }
      const without = arr.filter(x => x !== 'Único')
      if(without.includes(t)) { delete mins[t]; delete qtys[t]; return {...p, tallesArr:without.filter(x=>x!==t), tallesMins:mins, tallesQty:qtys} }
      return {...p, tallesArr:[...without,t]}
    })
  }

  const naConfirm = () => {
    const { code, name, cat:ncat, tallesArr, tallesMins, tallesQty, estante, altura, precio, detalle } = na
    if(!code || !name) { showToast('Completá código y nombre.'); return }
    if(tallesArr.length === 0) { showToast('Seleccioná al menos un talle.'); return }
    const ubic = SIN_ALTURA.includes(estante) ? estante : (estante||'1') + (altura||'A')
    const sizes = tallesArr.map(t => ({talle:t, qty:tallesQty[t]||0, min:tallesMins[t]||0}))
    const precioNum = parseFloat(precio)||0
    const fecha = today()
    setDb(s => {
      let nextMov = s.nextMov
      const newMovs = sizes
        .filter(sz => sz.qty > 0)
        .map(sz => ({id:nextMov++, code, name, tipo:'entrada', fecha, talle:sz.talle, qty:sz.qty, detalle:'Stock inicial', creadoPor:currentUser?.displayName||session}))
      // Si ya existe un registro con el mismo código y ubicación, fusionar talles
      const existing = s.articles.find(a => a.code === code && a.ubic === ubic)
      if (existing) {
        const mergedSizes = TALLE_ORDER.map(t => {
          const exSz = existing.sizes.find(z => z.talle === t)
          const newSz = sizes.find(z => z.talle === t)
          if (!exSz && !newSz) return null
          return { talle: t, qty: (exSz?.qty||0) + (newSz?.qty||0), min: Math.max(exSz?.min||0, newSz?.min||0) }
        }).filter(Boolean)
        const mergedPhotos = existing.photos?.length ? existing.photos : (na.photos||[])
        return {
          ...s,
          articles: s.articles.map(a => a.id === existing.id ? { ...a, sizes: mergedSizes, photos: mergedPhotos, precio: precioNum||a.precio, detalle: detalle||a.detalle } : a),
          movimientos: [...newMovs, ...s.movimientos],
          nextMov
        }
      }
      return {
        ...s,
        articles: [{id:s.nextId, code, name, cat:ncat, ubic, precio:precioNum, detalle:detalle||'', sizes, photos:na.photos||[]}, ...s.articles],
        nextId: s.nextId+1,
        movimientos: [...newMovs, ...s.movimientos],
        nextMov
      }
    })
    setModal(null); setView('inventario')
    showToast('Artículo «'+name+'» creado.')
  }

  // ---- Reponer ----
  const openReponer = () => { setRep({ qtys:{} }); setModal('reponer') }
  const repConfirm = () => {
    const entries = selA.sizes
      .map(s => ({ talle:s.talle, q:parseInt(rep.qtys[s.talle]||0, 10) }))
      .filter(e => e.q > 0)
    if(entries.length === 0) { showToast('Ingresá al menos una cantidad.'); return }
    const fecha = today()
    setDb(s => {
      let nextMov = s.nextMov
      const artName = selA.name
      const code = selA.code
      const articles = s.articles.map(a => {
        if(a.id !== selectedId) return a
        return {...a, sizes: a.sizes.map(z => { const e=entries.find(e=>e.talle===z.talle); return e ? {...z, qty:z.qty+e.q} : z })}
      })
      const newMovs = entries.map(e => ({id:nextMov++, code, name:artName, tipo:'entrada', fecha, talle:e.talle, qty:e.q, detalle:'Ingreso de stock', creadoPor:currentUser?.displayName||session}))
      return { ...s, articles, movimientos:[...newMovs,...s.movimientos], nextMov }
    })
    setModal(null)
    const tot = entries.reduce((s,e)=>s+e.q, 0)
    showToast('Entrada registrada: +'+tot+' u. en '+entries.length+' talle'+(entries.length>1?'s':'')+'.')
  }

  // ---- Ajuste ----
  const openAjuste = () => { setAj({ talle:'', cantidad:'' }); setModal('ajuste') }
  const ajConfirm = () => {
    if(!aj.talle || aj.cantidad === '') { showToast('Elegí talle e ingresá la cantidad contada.'); return }
    const q = parseInt(aj.cantidad, 10)
    if(isNaN(q) || q < 0) { showToast('Cantidad inválida.'); return }
    const code = selA.code; const fecha = today()
    const z0 = selA.sizes.find(z => z.talle === aj.talle); const cur = z0 ? z0.qty : 0
    const delta = q - cur
    if(delta === 0) { showToast('Sin cambios: el stock ya es '+q+'.'); setModal(null); return }
    setDb(s => {
      const artName = selA.name
      const articles = s.articles.map(a => { if(a.id!==selectedId) return a; return {...a, sizes:a.sizes.map(z => z.talle===aj.talle?{...z,qty:Math.max(0,q)}:z)} })
      const movimientos = [{id:s.nextMov, code, name:artName, tipo:(delta>0?'entrada':'salida'), fecha, talle:aj.talle, qty:Math.abs(delta), detalle:'Ajuste por recuento (de '+cur+' a '+q+')', creadoPor:currentUser?.displayName||session}, ...s.movimientos]
      return { ...s, articles:removeZeroStock(articles), movimientos, nextMov:s.nextMov+1 }
    })
    setModal(null)
    showToast('Stock ajustado: '+aj.talle+' = '+q+' ('+(delta>0?'+':'')+delta+').')
  }

  // ---- Mover talle ----
  const openMover = () => { setMv({ qtys:{}, estante:'1', altura:'A' }); setModal('mover') }

  const exportExcel = async () => {
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_NORM = {name:'Calibri',size:11}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Stock por Ubicación')
    const hasDetalle = filtered.some(a => a.detalle?.trim())
    const headers = ['UBICACIÓN','CÓDIGO','ARTÍCULO','CATEGORÍA','PRECIO',...TALLE_ORDER,'TOTAL', ...(hasDetalle?['OBSERVACIONES']:[])]
    ws.columns = headers.map((h,i) => {
      if(h==='OBSERVACIONES') return {header:h, width:30}
      return {header:h, width: i===2?32 : i===4?10 : i<5?14 : 7}
    })
    ws.getRow(1).eachCell(cell => { cell.fill=YELLOW; cell.font=F_BOLD; cell.border=BORDER; cell.alignment={horizontal:'center',vertical:'middle'} })
    ws.getRow(1).height = 20
    filtered.forEach(a => {
      const vals = [a.ubic||'—', a.code, a.name, a.cat, a.precio||0]
      TALLE_ORDER.forEach(t => { const sz=a.sizes.find(s=>s.talle===t); vals.push(sz?sz.qty:'') })
      vals.push(a.sizes.reduce((s,z)=>s+z.qty,0))
      if(hasDetalle) vals.push(a.detalle?.trim()||'')
      const row = ws.addRow(vals)
      row.eachCell(cell => { cell.font=F_NORM; cell.border=BORDER })
    })
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download=filterUbic?`stock-ubicacion-${filterUbic}.xlsx`:filterShelf?`stock-estanteria-${filterShelf}.xlsx`:'stock-deposito-peniarol.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }
  const exportProductoExcel = async () => {
    if (!detail) return
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const DARK   = {type:'pattern',pattern:'solid',fgColor:{argb:'FF1E1E1E'}}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_NORM = {name:'Calibri',size:11}
    const F_WITE = {name:'Calibri',size:11,bold:true,color:{argb:'FFFFFFFF'}}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Stock por Ubicación')
    ws.columns = [{header:'UBICACIÓN',width:14},{header:'TALLE',width:10},{header:'CANTIDAD',width:12}]
    ws.getRow(1).eachCell(cell => { cell.fill=YELLOW; cell.font=F_BOLD; cell.border=BORDER; cell.alignment={horizontal:'center',vertical:'middle'} })
    let total = 0
    detail.entries.forEach(entry => {
      entry.sizes.filter(s=>s.qty>0).forEach(s => {
        const row = ws.addRow([entry.ubic||'—', s.talle, s.qty])
        row.eachCell(cell => { cell.font=F_NORM; cell.border=BORDER; cell.alignment={horizontal:'center'} })
        row.getCell(1).alignment={horizontal:'left'}
        total += s.qty
      })
    })
    const totRow = ws.addRow(['TOTAL','',total])
    totRow.eachCell(cell => { cell.fill=DARK; cell.font=F_WITE; cell.border=BORDER; cell.alignment={horizontal:'center'} })
    totRow.getCell(1).alignment={horizontal:'left'}
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download=`stock-${detail.code}-${detail.name.replace(/\s+/g,'-')}.xlsx`; a.click()
    URL.revokeObjectURL(url)
  }
  const downloadPlantelExcel = async () => {
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_NORM = {name:'Calibri',size:11}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Plantel')
    ws.columns = [
      {header:'Nº', width:6}, {header:'NOMBRE', width:28}, {header:'POSICIÓN', width:12},
      {header:'CAMISETA', width:12}, {header:'SHORT', width:10},
    ]
    ws.getRow(1).eachCell(cell => { cell.fill=YELLOW; cell.font=F_BOLD; cell.border=BORDER; cell.alignment={horizontal:'center',vertical:'middle'} })
    ws.getRow(1).height = 20
    ;(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).forEach(j => {
      const row = ws.addRow([j.numero||'', j.nombre, j.posicion||'Jugador', j.talleCamiseta, j.talleShort])
      row.eachCell(cell => { cell.font=F_NORM; cell.border=BORDER })
    })
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download='plantel-peniarol.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }
  const downloadEntrenamientoExcel = async () => {
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_NORM = {name:'Calibri',size:11}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Entrenamiento')
    ws.columns = [
      {header:'Nº', width:6}, {header:'NOMBRE', width:28}, {header:'POSICIÓN', width:12},
      {header:'REMERA', width:10}, {header:'BUZO', width:10}, {header:'CAMP. LLUVIA', width:13},
      {header:'SHORT', width:10}, {header:'PANTALÓN', width:12}, {header:'REM. TÉRMICA', width:14}, {header:'CALZA', width:10},
    ]
    ws.getRow(1).eachCell(cell => { cell.fill=YELLOW; cell.font=F_BOLD; cell.border=BORDER; cell.alignment={horizontal:'center',vertical:'middle'} })
    ws.getRow(1).height = 20
    ;(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).forEach(j => {
      const e = j.tallesEntrenamiento || {}
      const row = ws.addRow([j.numero||'', j.nombre, j.posicion||'Jugador', e.remera||'', e.buzo||'', e.camperaLluvia||'', e.short||'', e.pantalon||'', e.remeraTermica||'', e.calza||''])
      row.eachCell(cell => { cell.font=F_NORM; cell.border=BORDER })
    })
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download='indumentaria-entrenamiento.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }
  const downloadCasualExcel = async () => {
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const F_BOLD = {name:'Calibri',size:11,bold:true}
    const F_NORM = {name:'Calibri',size:11}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Casual')
    ws.columns = [
      {header:'Nº', width:6}, {header:'NOMBRE', width:28}, {header:'POSICIÓN', width:12},
      {header:'REMERA', width:10}, {header:'CAMPERA', width:12}, {header:'PANTALÓN', width:12}, {header:'SHORT', width:10},
    ]
    ws.getRow(1).eachCell(cell => { cell.fill=YELLOW; cell.font=F_BOLD; cell.border=BORDER; cell.alignment={horizontal:'center',vertical:'middle'} })
    ws.getRow(1).height = 20
    ;(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).forEach(j => {
      const c = j.tallesCasual || {}
      const row = ws.addRow([j.numero||'', j.nombre, j.posicion||'Jugador', c.remera||'', c.campera||'', c.pantalon||'', c.short||''])
      row.eachCell(cell => { cell.font=F_NORM; cell.border=BORDER })
    })
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download='indumentaria-casual.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }
  const mvConfirm = () => {
    const toMove = Object.entries(mv.qtys).map(([t,q]) => [t, parseInt(q,10)||0]).filter(([,q]) => q > 0)
    if(toMove.length === 0) { showToast('Ingresá la cantidad a mover en al menos un talle.'); return }
    const newUbic = SIN_ALTURA.includes(mv.estante) ? mv.estante : mv.estante + mv.altura
    if(newUbic === selA.ubic) { showToast('La ubicación destino es la misma que la actual.'); return }
    for(const [t, q] of toMove) {
      const src = selA.sizes.find(sz => sz.talle === t)
      if(!src || q > src.qty) { showToast('Stock insuficiente para talle ' + t + '.'); return }
    }
    let newDbState = null
    setDb(prev => {
      const code = curCode()
      let arts = [...prev.articles]
      let nextId = prev.nextId
      // Reducir stock en origen
      arts = arts.map(a => {
        if(a.id !== selA.id) return a
        const newSizes = a.sizes.map(sz => {
          const q = parseInt(mv.qtys[sz.talle],10)||0
          return q > 0 ? {...sz, qty: sz.qty - q} : sz
        }).filter(sz => sz.qty > 0)
        return newSizes.length === 0 ? null : {...a, sizes: newSizes}
      }).filter(Boolean)
      // Agregar en destino
      const targetEntry = arts.find(a => a.code === code && a.ubic === newUbic)
      const srcPhotos = selA.photos?.length ? selA.photos : (selA.photo ? [selA.photo] : [])
      if(targetEntry) {
        arts = arts.map(a => {
          if(a.id !== targetEntry.id) return a
          const newSizes = [...a.sizes]
          toMove.forEach(([t, q]) => {
            const src = selA.sizes.find(sz => sz.talle === t)
            const idx = newSizes.findIndex(sz => sz.talle === t)
            if(idx >= 0) newSizes[idx] = {...newSizes[idx], qty: newSizes[idx].qty + q}
            else newSizes.push({talle:t, qty:q, min:src?.min||0})
          })
          const photos = a.photos?.length ? a.photos : srcPhotos
          return {...a, sizes: newSizes, photos}
        })
      } else {
        const newSizes = toMove.map(([t, q]) => {
          const src = selA.sizes.find(sz => sz.talle === t)
          return {talle:t, qty:q, min:src?.min||0}
        })
        arts = [...arts, {id:nextId++, code, name:selA.name, cat:selA.cat, ubic:newUbic, sizes:newSizes, precio:selA.precio||0, photos:srcPhotos}]
      }
      const r = {...prev, articles:arts, nextId}
      newDbState = r; return r
    })
    if (newDbState) saveToSupabase(newDbState)
    setModal(null); setView('inventario')
    showToast('Movido a ' + (SIN_ALTURA.includes(mv.estante) ? mv.estante : mv.estante + mv.altura) + '.')
  }

  // ---- Editar ----
  const openEdit = () => {
    const a = db.articles.find(x => x.id === selectedId); if(!a) return
    const photos = a.photos?.length ? a.photos : (a.photo ? [a.photo] : [])
    const sizes = a.sizes.map(s=>({...s}))
    setEditing({id:a.id, code:a.code, name:a.name, cat:a.cat, ubic:a.ubic||'', precio:a.precio||'', detalle:a.detalle||'', photos, sizes, _origSizes:sizes}); setModal('edit')
  }
  const saveEdit = async () => {
    if(!editing.code.trim() || !editing.name.trim()) { showToast('Completá código y nombre.'); return }
    const newCode = editing.code.trim()
    const newPhotos = editing.photos || []
    const newSizes = (editing.sizes || []).filter(s => s.qty > 0 || (editing._origSizes||[]).find(o=>o.talle===s.talle))
    let newDbState = null
    setDb(s => {
      const origArt = s.articles.find(a => a.id === editing.id)
      const origSizes = origArt?.sizes || []
      let nextMov = s.nextMov
      const fecha = today()
      const newMovs = (editing.sizes||[]).filter(sz => {
        const orig = origSizes.find(o => o.talle === sz.talle)
        return !orig && sz.qty > 0
      }).map(sz => ({id:nextMov++, code:newCode, name:editing.name.trim(), tipo:'entrada', fecha, talle:sz.talle, qty:sz.qty, detalle:'Stock inicial (nuevo talle)', creadoPor:currentUser?.displayName||session}))
      const r = {
        ...s,
        nextMov,
        movimientos: [...newMovs, ...s.movimientos],
        articles: s.articles.map(a => {
          if(a.id === editing.id) return {...a, code:newCode, name:editing.name.trim(), cat:editing.cat, ubic:editing.ubic.trim(), precio:parseFloat(editing.precio)||0, detalle:editing.detalle||'', photos:newPhotos, photo:'', sizes:newSizes}
          if(a.code === newCode) {
            const existingPhotos = a.photos?.length ? a.photos : (a.photo ? [a.photo] : [])
            return {...a, name:editing.name.trim(), cat:editing.cat, photos:newPhotos.length ? newPhotos : existingPhotos, photo:''}
          }
          return a
        })
      }
      newDbState=r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setModal(null); showToast('Artículo actualizado.')
  }
  // Achica la foto, la sube y devuelve el enlace (null si no se pudo)
  const compressImage = (file) => new Promise(resolve => {
    const fallo = (err) => { console.error('[Foto]', err); showToast('No se pudo subir la foto. Verificá la conexión e intentá de nuevo.'); resolve(null) }
    const reader = new FileReader()
    reader.onerror = () => fallo(reader.error)
    reader.onload = e => {
      const img = new Image()
      img.onload = () => {
        const MAX = 900
        let w = img.width, h = img.height
        if (w > MAX || h > MAX) { const r = Math.min(MAX/w, MAX/h); w = Math.round(w*r); h = Math.round(h*r) }
        const canvas = document.createElement('canvas')
        canvas.width = w; canvas.height = h
        canvas.getContext('2d').drawImage(img, 0, 0, w, h)
        canvas.toBlob(blob => {
          if (!blob) return fallo('No se pudo procesar la imagen')
          subirFoto(blob).then(resolve, fallo)
        }, 'image/jpeg', 0.78)
      }
      img.onerror = () => fallo('Formato de imagen no soportado')
      img.src = e.target.result
    }
    reader.readAsDataURL(file)
  })

  // ---- Eliminar ----
  const askDeleteDelivery = (id) => {
    const d = db.deliveries.find(x => x.id === id)
    setConfirm({kind:'delivery', id, title:'Eliminar entrega', msg:'Se eliminará la entrega'+(d&&d.persona?' a '+d.persona:'')+' y se restituirá el stock. ¿Confirmás?'})
  }
  const askDeleteMov = (id) => {
    setConfirm({kind:'mov', id, title:'Eliminar movimiento', msg:'Se eliminará el movimiento y se revertirá su efecto en el stock. ¿Confirmás?'})
  }
  const confirmYes = () => {
    const c = confirm; if(!c) return
    if(c.kind === 'delivery') {
      setDb(s => {
        const del = s.deliveries.find(d => d.id === c.id); if(!del) return {...s}
        const articles = restituirStock(s.articles, del.lines)
        return {...s, articles, deliveries:s.deliveries.filter(d=>d.id!==c.id), movimientos:s.movimientos.filter(m=>m.delId!==c.id)}
      })
      showToast('Entrega eliminada y stock restituido.')
    } else {
      setDb(s => {
        const m = s.movimientos.find(x => x.id === c.id); if(!m) return {...s}
        const articles = s.articles.map(a => ({...a, sizes:a.sizes.map(z=>({...z}))}))
        const a = articles.find(x => x.code === m.code); const z = a && a.sizes.find(x => x.talle === m.talle)
        if(z) { if(m.tipo==='entrada') z.qty=Math.max(0,z.qty-m.qty); else z.qty+=m.qty }
        return {...s, articles, movimientos:s.movimientos.filter(x=>x.id!==c.id)}
      })
      showToast('Movimiento eliminado y stock corregido.')
    }
    setConfirm(null)
  }

  // ---- Admin: marcar aceptado sin notificación ----
  const adminAceptar = (delId) => {
    setDb(s => {
      const deliveries = s.deliveries.map(d => d.id === delId ? {...d, status:'aceptado', confirmedAt:today()} : d)
      return {...s, deliveries}
    })
    showToast('Entrega marcada como aceptada.')
  }

  // ---- Receptor: aceptar / rechazar entrega ----
  const getCreadorEmail = (del) => {
    if (del?.creadoPorEmail) return del.creadoPorEmail
    const u = db.users.find(u => u.displayName === del?.creadoPor || u.username === del?.creadoPor)
    return u?.username || null
  }
  const confirmarEntrega = async (delId, aceptar, motivo) => {
    const { data: momento, error } = await supabase.rpc('ind_confirmar_entrega', { p_id: delId, p_aceptar: aceptar, p_motivo: motivo || '' })
    if (error) {
      console.error('[Entrega]', error.message)
      showToast(error.code === 'P0001' ? 'Esa entrega ya no está pendiente. Actualizá la página.' : 'No se pudo confirmar la entrega. Verificá la conexión.')
      return false
    }
    const ts = new Date(momento).getTime()
    ownSaveTimestamp = Math.max(ownSaveTimestamp, ts)
    try { realtimeChannel?.send({ type: 'broadcast', event: 'saved', payload: { ts } }) } catch {}
    return true
  }
  const receptorAceptar = async (delId) => {
    const del = db.deliveries.find(d => d.id === delId)
    if (!puedeGuardar && !await confirmarEntrega(delId, true)) return
    setDb(s => {
      const deliveries = s.deliveries.map(d => d.id === delId ? {...d, status:'aceptado', confirmedAt:today()} : d)
      return {...s, deliveries}
    })
    showToast('Entrega aceptada.')
    const creadorEmail = getCreadorEmail(del)
    if (creadorEmail) {
      avisar('/api/notify-confirmacion', { type:'aceptado', to: creadorEmail, creadorDisplayName: del.creadoPor, receptorNombre: currentUser?.displayName||session, delId, lines: del.lines, persona: del.persona }).catch(() => {})
    }
  }
  const receptorRechazar = async (delId, motivo) => {
    const del = db.deliveries.find(d => d.id === delId)
    if (!puedeGuardar && !await confirmarEntrega(delId, false, motivo)) return
    setDb(s => {
      const del = s.deliveries.find(d => d.id === delId); if(!del) return {...s}
      // revert stock
      const articles = restituirStock(s.articles, del.lines)
      const deliveries = s.deliveries.map(d => d.id === delId ? {...d, status:'rechazado', confirmedAt:today(), motivoRechazo: motivo||''} : d)
      return {...s, articles, deliveries}
    })
    setRechazarModal({ delId: null, motivo: '' })
    showToast('Entrega rechazada y stock restituido.')
    const creadorEmail = getCreadorEmail(del)
    if (creadorEmail) {
      avisar('/api/notify-confirmacion', { type:'rechazado', to: creadorEmail, creadorDisplayName: del.creadoPor, receptorNombre: currentUser?.displayName||session, delId, lines: del.lines, persona: del.persona, motivo }).catch(() => {})
    }
  }

  // ---- Derived data ----
  const { articles, deliveries, movimientos } = db
  const codeName = articles.reduce((acc, a) => { acc[a.code] = a.name; return acc }, {})

  // Current user role
  const allUsers = db.users
  const currentUser = allUsers.find(u => u.username === session) || null
  const isReceptor  = currentUser?.role === 'receptor' || currentUser?.role === 'receptor_reposiciones'
  const isReceptorReposiciones = currentUser?.role === 'receptor_reposiciones'
  puedeGuardar = ROLES_EDITAN.includes(currentUser?.role)
  const isSoloVista = currentUser?.role === 'solo-vista'
  const isAdmin = currentUser?.role === 'admin' || currentUser?.role === 'admin-palacio'
  const hideMoney = currentUser?.role === 'admin-palacio'

  // Marcar como vistos los cambios de Reposiciones (rol Receptor + Reposiciones) apenas el admin entra a esa sección
  useEffect(() => {
    if (view === 'reposiciones' && isAdmin && (db.repoAlertas||[]).length > 0) {
      setDb(s => ({...s, repoAlertas:[]}))
    }
  }, [view, currentUser?.role])

  // Receptor users list (for the delivery modal selector)
  const receptorUsers = allUsers.filter(u => u.status === 'aprobado')

  // KPIs: count unique codes, group by code for category totals
  const byCodeMap = {}
  articles.forEach(a => {
    if(!byCodeMap[a.code]) byCodeMap[a.code] = { cat: a.cat, qty: 0 }
    byCodeMap[a.code].qty += total(a)
  })
  const catTotal = cat => Object.values(byCodeMap).filter(v => v.cat === cat).reduce((s, v) => s + v.qty, 0)

  const kpis = {
    articulos: new Set(articles.filter(a => total(a) > 0).map(a => a.code)).size,
    unidades: fmt(articles.reduce((s,a) => s + total(a), 0)),
    valorStock: articles.reduce((s,a) => s + (a.precio||0) * total(a), 0),
    entrenamiento: fmt(catTotal('Entrenamiento')),
    juego: fmt(catTotal('Juego')),
    casual: fmt(catTotal('Casual')),
    bajo: articles.filter(isLow).length,
    entregas: deliveries.length,
    sinFoto: new Set(articles.filter(a => !a.photos?.length && !a.photo).map(a => a.code)).size,
  }

  const normStr = s => s.normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase()
  const q = normStr(search.trim())
  let filtered = articles.filter(a => total(a) > 0 && (cat==='Todas' || a.cat===cat))
  if(q) filtered = filtered.filter(a => normStr(a.name).includes(q) || normStr(a.code).includes(q) || normStr(a.ubic||'').includes(q))
  const parseUbic = u => {
    if(!u || u==='—') return { n: Infinity, l: '' }
    const m = u.match(/^(\d+)(.*)$/)
    return m ? { n: parseInt(m[1], 10), l: m[2] } : { n: Infinity, l: u }
  }
  if(filterUbic) filtered = filtered.filter(a => (a.ubic||'') === filterUbic)
  else if(filterShelf) {
    const shelfNum = parseInt(filterShelf, 10)
    filtered = isNaN(shelfNum)
      ? filtered.filter(a => (a.ubic||'') === filterShelf)
      : filtered.filter(a => parseUbic(a.ubic||'').n === shelfNum)
  }
  filtered = [...filtered].sort((a, b) => {
    const ua = parseUbic(a.ubic), ub = parseUbic(b.ubic)
    if(ua.n !== ub.n) return ua.n - ub.n
    return ua.l.localeCompare(ub.l)
  })

  const availableUbics = [...new Set(articles.map(a => a.ubic).filter(Boolean))].sort((a,b) => {
    const pa = parseUbic(a), pb = parseUbic(b)
    if(pa.n !== pb.n) return pa.n - pb.n
    return pa.l.localeCompare(pb.l)
  })
  const numericShelves = [...new Set(availableUbics.map(u => parseUbic(u).n).filter(n => n !== Infinity))].sort((a,b) => a-b).map(String)
  const nonNumericUbics = availableUbics.filter(u => parseUbic(u).n === Infinity)
  const isNumericShelf = filterShelf && numericShelves.includes(filterShelf)
  const availableHeights = isNumericShelf
    ? availableUbics.filter(u => String(parseUbic(u).n) === filterShelf).map(u => parseUbic(u).l).filter(Boolean)
    : []

  // Group by code for inventory rows
  const groupedCodes = {}
  filtered.forEach(a => {
    if(!groupedCodes[a.code]) groupedCodes[a.code] = { ...a, _entries: [a] }
    else groupedCodes[a.code]._entries.push(a)
  })
  const invRows = Object.values(groupedCodes).map(g => {
    const allSizes = g._entries.flatMap(e => e.sizes)
    const tot = allSizes.reduce((s, z) => s + z.qty, 0)
    const low = g._entries.some(e => isLow(e))
    const sortedEntries = [...g._entries].sort((a, b) => {
      const ua = parseUbic(a.ubic), ub = parseUbic(b.ubic)
      if(ua.n !== ub.n) return ua.n - ub.n
      return ua.l.localeCompare(ub.l)
    })
    const ubics = [...new Set(sortedEntries.map(e => e.ubic).filter(Boolean))].join(' · ')
    const entryWithPhoto = g._entries.find(x => x.photos?.length || x.photo)
    const photos = entryWithPhoto ? (entryWithPhoto.photos?.length ? entryWithPhoto.photos : [entryWithPhoto.photo]) : []
    return {
      ...g,
      total: tot,
      totalFmt: fmt(tot),
      sizesLabel: TALLE_ORDER.filter(t => allSizes.some(s => s.talle === t)).join(' · '),
      low,
      ubic: ubics || '—',
      _firstUbic: sortedEntries[0]?.ubic || '',
      precio: g.precio || 0,
      dupUbic: false,
      photos,
    }
  }).sort((a, b) => {
    const ua = parseUbic(a._firstUbic), ub = parseUbic(b._firstUbic)
    if(ua.n !== ub.n) return ua.n - ub.n
    return ua.l.localeCompare(ub.l)
  })

  const lowList = articles.filter(isLow).map(a => ({
    ...a,
    tallesEnMin: a.sizes.filter(s => (s.min||0) > 0 && s.qty === s.min).length,
    tallesBajo:  a.sizes.filter(s => (s.min||0) > 0 && s.qty < s.min).length,
  }))

  // Talles duplicados: mismo código+talle en más de una ubicación, con stock > 0
  const codeTalleCounts = {}
  articles.forEach(a => a.sizes.forEach(s => {
    if ((s.qty||0) === 0) return
    const k = a.code + ':' + s.talle
    codeTalleCounts[k] = (codeTalleCounts[k]||0)+1
  }))
  const dupCodes = [...new Set(
    articles.filter(a => a.sizes.some(s => codeTalleCounts[a.code+':'+s.talle] > 1)).map(a => a.code)
  )]
  const dupList = dupCodes.map(code => {
    const entries = articles.filter(a => a.code === code)
    const talleUbics = {}
    entries.forEach(a => a.sizes.forEach(s => {
      if ((s.qty||0) === 0) return
      if(!talleUbics[s.talle]) talleUbics[s.talle] = []
      talleUbics[s.talle].push(a.ubic || '—')
    }))
    const tallesDup = Object.entries(talleUbics)
      .filter(([, ubics]) => ubics.length > 1)
      .map(([talle, ubics]) => ({ talle, ubics }))
    return { code, name: entries[0].name, tallesDup }
  }).filter(d => d.tallesDup.length > 0 && !d.name.normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().includes('camperon'))

  const delEnrich = d => {
    const totalUd = d.lines.reduce((s,l) => s+l.qty, 0)
    const resumen = d.lines.map(l => (codeName[l.code]||l.code)+' '+l.talle+' ×'+l.qty).join(' · ')
    return {...d, totalUd, resumen, ini:ini(d.persona||d.receptor)}
  }
  const deliveryRows = deliveries.map(delEnrich)
  const deliveryReceptores = [...new Set(deliveries.map(d => d.receptor).filter(Boolean))]
  const REP_FILTER = 'Reposiciones 1° División'
  const deliveryReceptoresOrdenados = [
    ...(deliveryReceptores.includes('1° División') ? ['1° División'] : []),
    REP_FILTER,
    ...deliveryReceptores.filter(r => r !== '1° División'),
  ]
  const deportesAnexosDisciplinas = [...new Set(deliveries.filter(d => d.receptor==='Deportes Anexos' && d.disciplina).map(d => d.disciplina))].sort()
  const filteredDeliveryRows = deliveryRows
    .filter(d => !delFilterReceptor || delFilterReceptor === REP_FILTER || d.receptor === delFilterReceptor)
    .filter(d => delFilterReceptor !== 'Deportes Anexos' || !delFilterDisciplina || d.disciplina === delFilterDisciplina)
    .filter(d => !delFilterPersona || normStr(d.persona).includes(normStr(delFilterPersona)) || normStr(d.obs||'').includes(normStr(delFilterPersona)))
    .filter(d => delFilterReceptor !== 'Protocolo' || !delFilterPaga || d.paga === delFilterPaga)
    .filter(d => !delFilterPrenda || d.lines.some(l => normStr(codeName[l.code]||'').includes(normStr(delFilterPrenda)) || normStr(l.code||'').includes(normStr(delFilterPrenda))))
    .sort((a, b) => { const toISO = f => f ? f.split('/').reverse().join('-') : ''; return toISO(b.fecha).localeCompare(toISO(a.fecha)) })
  const repRows = (db.reposiciones||[]).map(r => {
    const totalCamisetas = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
    const totalShorts = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
    const parts = []
    if (totalCamisetas) parts.push(`${totalCamisetas} camiseta${totalCamisetas!==1?'s':''}`)
    if (totalShorts) parts.push(`${totalShorts} short${totalShorts!==1?'s':''}`)
    return { id:r.id, fecha:r.fecha, persona:r.concepto, subLabel:r.torneo||'', ini:ini(r.concepto), resumen:parts.join(' · ')||'—', totalUd:totalCamisetas+totalShorts, creadoPor:r.creadoPor, _rep:r }
  })
  const filteredRepRows = repRows.filter(r => !delFilterPersona || normStr(r.persona).includes(normStr(delFilterPersona)))
  const recentDeliveries = deliveries.slice(0,4).map(delEnrich)
  const pendingApprovals = db.users.filter(u => u.status === 'pendiente')
  const pendingSeparar = deliveries.filter(d => d.status === 'pendiente_separar')
  const pendingDeliveries = deliveries
    .filter(d => d.status === 'pendiente' && d.toUser)
    .map(d => {
      const u = db.users.find(x => x.username === d.toUser)
      const totalUd = d.lines.reduce((s,l) => s+l.qty, 0)
      return { ...d, totalUd, displayName: u?.displayName || d.toUser, ini: ini(u?.displayName || d.toUser) }
    })

  const movKind = m => {
    const d = m.detalle||''
    if(d.startsWith('Entrega')) return 'entrega'
    if(d.startsWith('Devolución')) return 'devolucion'
    if(d.startsWith('Ajuste')) return 'ajuste'
    return 'ingreso'
  }
  const movChipDefs = [['Todos',null],['Entregas','entrega'],['Devoluciones','devolucion'],['Ajustes','ajuste'],['Ingresos','ingreso']]
  const movFilterKind = (movChipDefs.find(c=>c[0]===movFilter)||[])[1]
  const movRows = movimientos.filter(m => !movFilterKind || movKind(m)===movFilterKind)

  const saveUti = async () => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de guardar.'); return }
    if(!utiForm.numero.trim()) { showToast('Ingresá el número de camiseta.'); return }
    const ubic = utiForm.utiEstante + utiForm.utiAltura
    const toSave = {...utiForm, ubic, cantidad: Math.max(1, Number(utiForm.cantidad)||1)}
    let newDbState = null
    setDb(prev => {
      const list = prev.camisetasUtileria || []
      let newList
      if(utiForm.id !== null) {
        newList = list.map(c => c.id === utiForm.id ? toSave : c)
      } else {
        const newId = list.length > 0 ? Math.max(...list.map(c => c.id)) + 1 : 1
        newList = [...list, {...toSave, id: newId}]
      }
      const r = {...prev, camisetasUtileria: newList}
      newDbState = r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setUtiModal(false)
    showToast(utiForm.id !== null ? 'Camiseta actualizada.' : 'Camiseta agregada.')
  }
  const deleteUti = async (id) => {
    let newDbState = null
    setDb(prev => {
      const r = {...prev, camisetasUtileria: (prev.camisetasUtileria||[]).filter(c => c.id !== id)}
      newDbState = r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) showToast('Error al eliminar. Verificá la conexión.')
    else showToast('Camiseta eliminada.')
  }

  const TORNEO_FECHAS = {
    'APERTURA':     [...Array.from({length:15},(_,i)=>String(i+1)),'Final'],
    'CLAUSURA':     [...Array.from({length:15},(_,i)=>String(i+1)),'Final'],
    'INTERMEDIO':   [...Array.from({length:7},(_,i)=>String(i+1)),'Final'],
    'LIBERTADORES': [...Array.from({length:6},(_,i)=>String(i+1)),'Octavos de Final','Cuartos de Final','Semifinales','Final'],
    'SUDAMERICANA': [...Array.from({length:6},(_,i)=>String(i+1)),'Dieciseisavos de Final','Cuartos de Final','Semifinales','Final'],
    'COPA AUF':     Array.from({length:3},(_,i)=>String(i+1)),
  }
  const TORNEOS_CON_FECHA = Object.keys(TORNEO_FECHAS)
  const openRepModal = () => {
    const initialForm = {
      editId:null,
      concepto:'',
      descuento:true,
      torneo:'APERTURA',
      fechaTorneo:'1',
      fechaPartido:'',
      tipoCamisetaJugador: REP_TIPOS_JUGADOR[0],
      tipoCamisetaGolero: REP_TIPOS_GOLERO[0],
      rows:(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).map(j=>({...j,cantCamiseta:'',cantShort:'',descuentoCamiseta:null,descuentoShort:null})),
      extraRows:[], observaciones:''
    }
    repFormSnapshotRef.current = JSON.stringify(initialForm)
    repSavedRef.current = false
    repDirtyRef.current = false
    repInitializedRef.current = false
    setRepForm(initialForm)
    setRepModal(true)
  }
  const openRepEdit = (rep) => {
    const plantel = (db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
    const matchedIdx = new Set()
    const plantelRows = plantel.map(j => {
      const idx = (rep.jugadores||[]).findIndex(jj => jj.nombre===j.nombre || (j.numero && String(jj.numero)===String(j.numero)))
      if (idx >= 0) matchedIdx.add(idx)
      const ex = idx >= 0 ? rep.jugadores[idx] : null
      const descFallback = ex ? ex.descuento !== false : true
      const toD = (val, fallback) => val===true||val===null||val===undefined ? null : val===false ? 0 : typeof val==='number' ? val : (fallback ? null : 0)
      return { ...j, cantCamiseta: ex ? String(ex.cantCamiseta) : '', cantShort: ex ? String(ex.cantShort) : '',
        descuentoCamiseta: ex ? toD(ex.descuentoCamiseta, descFallback) : null,
        descuentoShort: ex ? toD(ex.descuentoShort, descFallback) : null }
    })
    const extraRows = (rep.jugadores||[])
      .map((jj,idx) => ({jj,idx}))
      .filter(({idx}) => !matchedIdx.has(idx))
      .map(({jj}) => ({
        numero:String(jj.numero||''), nombre:jj.nombre||'',
        talleCamiseta:jj.talleCamiseta||'L', talleShort:jj.talleShort||'L',
        cantCamiseta:String(jj.cantCamiseta||''), cantShort:String(jj.cantShort||''),
        descuentoCamiseta:jj.descuentoCamiseta===false?0:(typeof jj.descuentoCamiseta==='number'?jj.descuentoCamiseta:null), descuentoShort:jj.descuentoShort===false?0:(typeof jj.descuentoShort==='number'?jj.descuentoShort:null)
      }))
    const editForm = {
      editId: rep.id,
      concepto: rep.concepto,
      descuento: rep.descuento !== false,
      torneo: rep.torneo || 'APERTURA',
      fechaTorneo: rep.fechaTorneo != null ? String(rep.fechaTorneo) : '1',
      fechaPartido: rep.fechaPartido || '',
      tipoCamisetaJugador: rep.tipoCamisetaJugador || REP_TIPOS_JUGADOR[0],
      tipoCamisetaGolero: rep.tipoCamisetaGolero || REP_TIPOS_GOLERO[0],
      rows: plantelRows,
      extraRows, observaciones: rep.observaciones || ''
    }
    repFormSnapshotRef.current = JSON.stringify(editForm)
    repSavedRef.current = false
    repDirtyRef.current = false
    repInitializedRef.current = false
    setRepForm(editForm)
    setRepDetail(null)
    setRepModal(true)
  }
  const closeRepModal = () => {
    if (repSaving) return
    if (repSavedRef.current) { setRepModal(false); return }
    if (repDirtyRef.current && !window.confirm('¿Salir sin guardar? Los cambios se perderán.')) return
    setRepModal(false)
  }
  const setTodosDescuentos = (val) => setRepForm(p => ({
    ...p,
    rows: p.rows.map(r => ({...r, descuentoCamiseta: val, descuentoShort: val})),
    extraRows: (p.extraRows||[]).map(r => ({...r, descuentoCamiseta: val, descuentoShort: val}))
  }))
  const saveReposicion = async () => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de guardar.'); return }
    if (!repForm.concepto.trim()) { showToast('Ingresá el concepto.'); return }
    setRepSaving(true)
    const jugadores = repForm.rows
      .filter(r => Number(r.cantCamiseta)>0 || Number(r.cantShort)>0)
      .map(r => {
        const tipo = (r.posicion||'Jugador')==='Golero' ? repForm.tipoCamisetaGolero : repForm.tipoCamisetaJugador
        return { numero:r.numero, nombre:r.nombre, posicion:r.posicion||'Jugador',
          talleCamiseta:r.talleCamiseta, talleShort:r.talleShort,
          descuentoCamiseta:getDescCam(r), descuentoShort:getDescSht(r),
          tipoCamiseta: tipo, cantCamiseta:Number(r.cantCamiseta)||0, cantShort:Number(r.cantShort)||0 }
      })
    const extraJugadores = (repForm.extraRows||[])
      .filter(r => Number(r.cantCamiseta)>0 || Number(r.cantShort)>0)
      .map(r => ({
        numero:r.numero||'—', nombre:r.nombre||'', posicion:'Jugador',
        talleCamiseta:r.talleCamiseta||'L', talleShort:r.talleShort||'L',
        descuentoCamiseta:getDescCam(r), descuentoShort:getDescSht(r),
        tipoCamiseta:repForm.tipoCamisetaJugador,
        cantCamiseta:Number(r.cantCamiseta)||0, cantShort:Number(r.cantShort)||0
      }))
    const allJugadores = [...jugadores, ...extraJugadores]
    if (!allJugadores.length) { setRepSaving(false); showToast('Ingresá al menos una cantidad.'); return }
    const isEdit = !!repForm.editId
    const tieneFecha = TORNEOS_CON_FECHA.includes(repForm.torneo)
    const notifica = currentUser?.role === 'receptor_reposiciones'
    const pushAlerta = (s, tipo, concepto, detalle) => notifica
      ? [{id:Date.now(), tipo, concepto, detalle, por:currentUser?.displayName||session, fecha:today()}, ...(s.repoAlertas||[])]
      : (s.repoAlertas||[])
    clearTimeout(saveTimer.current)
    hasPendingSave.current = false
    manualSavingRef.current = true
    manualSaveInProgress = true
    const s = dbRef.current
    let newDbState
    if (isEdit) {
      const oldRep = (s.reposiciones||[]).find(r => r.id === repForm.editId)
      const cambios = []
      if (oldRep && oldRep.concepto !== repForm.concepto.trim()) cambios.push('cambió el nombre')
      if (oldRep && oldRep.torneo !== repForm.torneo) cambios.push(`cambió el torneo a ${repForm.torneo}`)
      if (oldRep) {
        const diffCount = allJugadores.filter(j => {
          const old = (oldRep.jugadores||[]).find(x => x.nombre === j.nombre)
          return !old || old.cantCamiseta !== j.cantCamiseta || old.cantShort !== j.cantShort
        }).length + (oldRep.jugadores||[]).filter(j => !allJugadores.find(x => x.nombre === j.nombre)).length
        if (diffCount > 0) cambios.push(`modificó cantidades de ${diffCount} jugador${diffCount !== 1 ? 'es' : ''}`)
      }
      const detalle = cambios.length > 0 ? cambios.join(', ') : null
      newDbState = {
        ...s,
        reposiciones: (s.reposiciones||[]).map(r => r.id===repForm.editId
          ? {...r, concepto:repForm.concepto.trim(), torneo:repForm.torneo, descuento:repForm.descuento,
              fechaTorneo: tieneFecha ? (repForm.fechaTorneo === 'Final' ? 'Final' : Number(repForm.fechaTorneo)) : null,
              fechaPartido: normFecha(repForm.fechaPartido)||null,
              observaciones: repForm.observaciones?.trim()||null,
              tipoCamisetaJugador:repForm.tipoCamisetaJugador, tipoCamisetaGolero:repForm.tipoCamisetaGolero, jugadores:allJugadores}
          : r),
        repoAlertas: pushAlerta(s, 'editar', repForm.concepto.trim(), detalle)
      }
      setDb(newDbState)
    } else {
      const rep = { id:s.nextRep, fecha:today(), concepto:repForm.concepto.trim(), creadoPor:currentUser?.displayName||session,
        torneo:repForm.torneo, fechaTorneo: tieneFecha ? (repForm.fechaTorneo === 'Final' ? 'Final' : Number(repForm.fechaTorneo)) : null, descuento:repForm.descuento,
        fechaPartido: normFecha(repForm.fechaPartido)||null,
        observaciones: repForm.observaciones?.trim()||null,
        tipoCamisetaJugador:repForm.tipoCamisetaJugador, tipoCamisetaGolero:repForm.tipoCamisetaGolero, jugadores:allJugadores }
      newDbState = { ...s, reposiciones:[rep,...(s.reposiciones||[])], nextRep:s.nextRep+1, repoAlertas: pushAlerta(s, 'crear', rep.concepto, null) }
      setDb(newDbState)
    }
    const ok = await saveToSupabase(newDbState || dbRef.current, true)
    manualSaveInProgress = false
    manualSavingRef.current = false
    repSavedRef.current = true
    setRepSaving(false)
    if (!ok) {
      showToast('⚠ Error al guardar. Intentá de nuevo.')
      return
    }
    setRepModal(false)
    showToast(isEdit ? 'Reposición actualizada.' : 'Reposición registrada.')
  }
  const deleteReposicion = async (id) => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de continuar.'); return }
    let newDbState = null
    setDb(s => {
      const rep = (s.reposiciones||[]).find(r=>r.id===id)
      const repoAlertas = currentUser?.role === 'receptor_reposiciones' && rep
        ? [{id:Date.now(), tipo:'eliminar', concepto:rep.concepto, detalle:null, por:currentUser?.displayName||session, fecha:today()}, ...(s.repoAlertas||[])]
        : (s.repoAlertas||[])
      const r = {...s, reposiciones:(s.reposiciones||[]).filter(r=>r.id!==id), repoAlertas}
      newDbState=r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al eliminar. Verificá la conexión.'); return }
    setRepDetail(null)
    showToast('Reposición eliminada.')
  }
  const exportRepToExcel = async (rep) => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet(rep.concepto.slice(0,31))
    ws.columns = [
      {width:8.5},{width:17.625},{width:9.25},{width:10.25},{width:6.5},{width:9.75}
    ]
    const YELLOW    = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const FILL_WHT  = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFFFFF'}}
    const FILL_GRAY = {type:'pattern',pattern:'solid',fgColor:{argb:'FFD0D0D0'}}
    const FILL_ORAN = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFE5CC'}}
    const FILL_CREM = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFF8E8'}}
    const F_BOLD    = {name:'Calibri',size:11,bold:true}
    const F_NORM    = {name:'Calibri',size:11}
    const CENTER    = {horizontal:'center',vertical:'middle'}
    const BORDER    = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const style = (cell,fill,font) => { cell.fill=fill; cell.font=font; cell.alignment=CENTER; cell.border=BORDER }
    const goleroFill = (j) => {
      if (j.posicion !== 'Golero') return FILL_WHT
      if (j.tipoCamiseta === 'NEGRO')   return FILL_GRAY
      if (j.tipoCamiseta === 'NARANJA') return FILL_ORAN
      if (j.tipoCamiseta === 'CREMA')   return FILL_CREM
      return FILL_WHT
    }

    // Fila 1: concepto - torneo fecha
    ws.mergeCells('A1:F1')
    const titulo = [rep.concepto.toUpperCase(), rep.torneo?(rep.torneo+(rep.fechaTorneo?(rep.fechaTorneo==='Final'||rep.fechaTorneo==='NaN'||Number.isNaN(rep.fechaTorneo)?' FINAL':' FECHA '+rep.fechaTorneo):'')):null].filter(Boolean).join(' - ')
    style(ws.getCell('A1'), YELLOW, F_BOLD); ws.getCell('A1').value = titulo; ws.getRow(1).height = 20

    // Fila 2: equipo tipo jugador / golero
    ws.mergeCells('A2:F2')
    const equipo = ['EQUIPO',rep.tipoCamisetaJugador||'','GOLERO',rep.tipoCamisetaGolero||''].join(' ').replace(/\s+/g,' ').trim()
    style(ws.getCell('A2'), YELLOW, F_BOLD); ws.getCell('A2').value = equipo; ws.getRow(2).height = 20

    // Fila 3: headers
    ;['NÚMERO','NOMBRE','CAMISETA','CANTIDAD','SHORT','CANTIDAD'].forEach((h,i) => {
      const c = ws.getRow(3).getCell(i+1); style(c, YELLOW, F_BOLD); c.value = h
    })
    ws.getRow(3).height = 20

    // Filas de jugadores
    ;(rep.jugadores||[]).forEach((j,idx) => {
      const r = ws.getRow(idx+4)
      r.height = 18
      const fill = goleroFill(j)
      ;[j.numero||'—', j.nombre||'—', j.talleCamiseta||'—', Number(j.cantCamiseta)||0, j.talleShort||'—', Number(j.cantShort)||0].forEach((v,i) => {
        const c = r.getCell(i+1); style(c, fill, F_NORM); c.value = v
      })
    })

    // Fila TOTAL
    const totN = (rep.jugadores||[]).length + 4
    const totCam = (rep.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
    const totSht = (rep.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
    ws.mergeCells(`A${totN}:B${totN}`)
    ws.getRow(totN).height = 20
    ;[[1,'TOTAL'],[3,''],[4,totCam],[5,''],[6,totSht]].forEach(([col,val]) => {
      const c = ws.getRow(totN).getCell(col); style(c, YELLOW, F_BOLD); c.value = val
    })

    // Descargar
    const buf = await wb.xlsx.writeBuffer()
    const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a'); a.href=url; a.download=`${rep.concepto.replace(/[\\/:*?"<>|]/g,'-')}.xlsx`; a.click()
    URL.revokeObjectURL(url)
  }
  const buildEntregasPorArticuloPdfHtml = (filterCode = null) => {
    const showMoney = !hideMoney
    const estadoLabel = st => st==='aceptado'?'Confirmada':st==='pendiente'?'Pendiente conf.':st==='pendiente_separar'?'Pend. separar':st==='devuelto'?'Devuelta':st||''
    const artMap = {}
    ;(db.deliveries||[]).forEach(d => {
      ;(d.lines||[]).forEach(l => {
        if (!artMap[l.code]) {
          const arts = db.articles.filter(a => a.code === l.code)
          const artWithPhoto = arts.find(a => a.photos?.length || a.photo)
          const photo = artWithPhoto ? (artWithPhoto.photos?.length ? artWithPhoto.photos[0] : artWithPhoto.photo) : null
          artMap[l.code] = { name: codeName[l.code]||l.code, code: l.code, photo, rows: [] }
        }
        artMap[l.code].rows.push({
          deliveryId: d.id,
          talle:   l.talle,
          qty:     l.qty,
          receptor: d.receptor + (d.disciplina ? ' · ' + d.disciplina : ''),
          persona: d.persona,
          fecha:   d.fecha,
          estado:  estadoLabel(d.status),
          paga:    showMoney ? (d.receptor==='Protocolo' ? (d.paga==='si'?'Sí':d.paga==='no'?'No':d.paga==='descuento'?'Desc. salario':'—') : '—') : null,
          monto:   showMoney ? (d.paga==='si' && d.monto>0 ? d.monto : null) : null,
        })
      })
    })
    const artGroups = Object.values(artMap).filter(a => !filterCode || String(a.code) === String(filterCode)).sort((a,b) => a.name.localeCompare(b.name,'es'))
    const moneyTh = showMoney ? '<th>MONTO</th>' : ''
    const totalEntregas = artGroups.reduce((s,a)=>s+a.rows.reduce((ss,r)=>ss+r.qty,0),0)
    // Totales por talle para el resumen final
    const talleTotals = {}
    artGroups.forEach(art => art.rows.forEach(r => { talleTotals[r.talle] = (talleTotals[r.talle]||0) + r.qty }))
    const talleSummary = TALLE_ORDER.filter(t => talleTotals[t]).map(t => ({talle:t, qty:talleTotals[t]}))
      .concat(Object.keys(talleTotals).filter(t => !TALLE_ORDER.includes(t)).map(t => ({talle:t, qty:talleTotals[t]})))
    const blocksHtml = artGroups.map(art => {
      const photoHtml = art.photo
        ? `<img src="${art.photo}" style="width:72px;height:72px;object-fit:cover;border-radius:6px;border:1px solid #ddd;flex-shrink:0;">`
        : `<div style="width:72px;height:72px;border-radius:6px;border:1px solid #ddd;display:flex;align-items:center;justify-content:center;color:#ccc;font-size:10px;text-align:center;flex-shrink:0;">Sin foto</div>`
      // Unificar entregas del mismo persona+fecha+receptor sumando talles y monto
      const mergeMap = {}
      art.rows.forEach(r => {
        const key = `${r.persona}||${r.receptor}`
        if (!mergeMap[key]) mergeMap[key] = { persona:r.persona, receptor:r.receptor, fechas:new Set(), talles:{}, monto:0, _seen:new Set() }
        mergeMap[key].fechas.add(r.fecha)
        mergeMap[key].talles[r.talle] = (mergeMap[key].talles[r.talle]||0) + r.qty
        if (!mergeMap[key]._seen.has(r.deliveryId)) {
          mergeMap[key].monto += (r.monto||0)
          mergeMap[key]._seen.add(r.deliveryId)
        }
      })
      const groups = Object.values(mergeMap)
        .map(g => ({ ...g, fecha: [...g.fechas].sort().join(' / ') }))
        .sort((a,b) => a.fecha.localeCompare(b.fecha) || a.persona.localeCompare(b.persona,'es'))
        .map(g => ({
          ...g,
          lines: TALLE_ORDER.filter(t => g.talles[t]).map(t => ({talle:t, qty:g.talles[t]}))
            .concat(Object.keys(g.talles).filter(t => !TALLE_ORDER.includes(t)).map(t => ({talle:t, qty:g.talles[t]})))
        }))
      const subtotal = groups.reduce((s,g) => s + g.lines.reduce((ss,l)=>ss+l.qty,0), 0)
      const rowsHtml = groups.map((g, gi) => {
        const span = g.lines.length
        const bg = gi%2===0?'#ffffff':'#f2f2f2'
        const sharedStyle = `background:${bg};border-top:1px solid #ebe9d8;vertical-align:middle;`
        const groupTotal = g.lines.reduce((s,l)=>s+l.qty,0)
        const borderTop = `border-top:2px solid ${gi%2===0?'#d8d8d8':'#c8c8c0'};`
        const trs = g.lines.map((l,i) => {
          const bt = i===0 ? borderTop : `border-top:1px solid #ebe9d8;`
          if (i===0) return `<tr style="background:${bg};">
            <td style="background:${bg};${bt}padding:6px 12px;white-space:nowrap;color:#555;font-size:11px;vertical-align:middle;">${g.fecha}</td>
            <td style="background:${bg};${bt}padding:6px 12px;font-weight:700;color:#111;vertical-align:middle;">${g.persona}</td>
            <td style="background:${bg};${bt}padding:6px 12px;color:#444;vertical-align:middle;">${g.receptor}</td>
            <td style="background:${bg};${bt}text-align:center;font-weight:700;padding:6px 8px;letter-spacing:.05em;vertical-align:middle;">${l.talle}</td>
            <td style="background:${bg};${bt}text-align:center;padding:6px 8px;vertical-align:middle;">${l.qty}</td>
            <td style="background:${bg};${bt}text-align:center;font-family:'Oswald',Arial,sans-serif;font-weight:700;font-size:16px;color:#1a1a1a;padding:6px 8px;vertical-align:middle;">${groupTotal}</td>
            ${showMoney?`<td style="background:${bg};${bt}text-align:right;font-family:'Courier New',monospace;padding:6px 12px;font-size:12px;vertical-align:middle;">${g.monto>0?'$ '+g.monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2}):'—'}</td>`:''}
          </tr>`
          return `<tr style="background:${bg};">
            <td style="background:${bg};${bt}padding:6px 12px;color:#bbb;font-size:10px;vertical-align:middle;"></td>
            <td style="background:${bg};${bt}padding:6px 12px;vertical-align:middle;"></td>
            <td style="background:${bg};${bt}padding:6px 12px;vertical-align:middle;"></td>
            <td style="background:${bg};${bt}text-align:center;font-weight:700;padding:6px 8px;letter-spacing:.05em;vertical-align:middle;">${l.talle}</td>
            <td style="background:${bg};${bt}text-align:center;padding:6px 8px;vertical-align:middle;">${l.qty}</td>
            <td style="background:${bg};${bt}padding:6px 8px;vertical-align:middle;"></td>
            ${showMoney?`<td style="background:${bg};${bt}padding:6px 12px;vertical-align:middle;"></td>`:''}
          </tr>`
        }).join('')
        return `<tbody style="break-inside:avoid;page-break-inside:avoid;">${trs}</tbody>`
      }).join('')
      const colMoney = showMoney ? '<col style="width:110px;">' : ''
      return `<div style="border:1px solid #ddd;border-top:3px solid #f2cb12;border-radius:8px;margin-bottom:20px;box-shadow:0 1px 4px rgba(0,0,0,.08);">
        <div style="display:flex;gap:14px;align-items:center;justify-content:space-between;padding:12px 16px;background:#1a1a1a;border-radius:5px 5px 0 0;">
          <div style="display:flex;gap:14px;align-items:center;">
            ${photoHtml}
            <div>
              <div style="font-family:'Oswald',Arial,sans-serif;font-size:16px;font-weight:700;color:#f2cb12;letter-spacing:.04em;">${art.name}</div>
              <div style="font-size:11px;color:#888;margin-top:3px;letter-spacing:.06em;">${art.code}</div>
            </div>
          </div>
          <div style="text-align:right;flex-shrink:0;">
            <div style="font-family:'Oswald',Arial,sans-serif;font-size:28px;font-weight:700;color:#f2cb12;line-height:1;">${subtotal}</div>
            <div style="font-size:10px;color:#888;letter-spacing:.08em;text-transform:uppercase;margin-top:2px;">unidades</div>
          </div>
        </div>
        <table style="width:100%;border-collapse:collapse;font-size:12px;">
          <colgroup>
            <col style="width:90px;">
            <col>
            <col style="width:130px;">
            <col style="width:58px;">
            <col style="width:72px;">
            <col style="width:62px;">
            ${colMoney}
          </colgroup>
          <thead>
            <tr style="background:#f5f5f0;">
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;text-align:left;border-bottom:2px solid #e0e0d8;">FECHA</th>
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;text-align:left;border-bottom:2px solid #e0e0d8;">PERSONA</th>
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;text-align:left;border-bottom:2px solid #e0e0d8;">GRUPO</th>
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 8px;text-align:center;border-bottom:2px solid #e0e0d8;">TALLE</th>
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 8px;text-align:center;border-bottom:2px solid #e0e0d8;">CANT.</th>
              <th style="font-family:'Oswald',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 8px;text-align:center;border-bottom:2px solid #e0e0d8;">TOTAL</th>
              ${showMoney?'<th style="font-family:\'Oswald\',Arial,sans-serif;font-weight:600;font-size:11px;letter-spacing:.08em;color:#888;padding:7px 12px;text-align:right;border-bottom:2px solid #e0e0d8;">MONTO</th>':''}
            </tr>
          </thead>
          ${rowsHtml}
        </table>
      </div>`
    }).join('')
    const fecha = new Date().toLocaleDateString('es-UY')
    return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Reporte de Entregas por Artículo</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
body{font-family:Arial,sans-serif;color:#111;background:#f7f7f5;padding:28px 32px 90px;font-size:12px;}
table td,table th{vertical-align:middle;}
.no-print{text-align:right;margin-bottom:20px;}
.no-print button{background:#1a1a1a;color:#f2cb12;border:none;padding:10px 24px;border-radius:6px;font-size:13px;font-weight:700;cursor:pointer;letter-spacing:.04em;}
.no-print button:hover{background:#333;}
@media print{
  .no-print{display:none;}
  .footer-fixed{display:none;}
  body{background:#f7f7f5;padding:14px 18px 20px;}
}
</style>
</head><body>
<div class="no-print"><button onclick="window.print()">Imprimir / Guardar PDF</button></div>
<div style="background:#1a1a1a;border-radius:10px;padding:18px 22px;margin-bottom:24px;display:flex;align-items:center;justify-content:center;gap:16px;">
  <img src="${window.location.origin}/escudo_blanco.png" style="height:56px;width:auto;display:block;align-self:center;" alt="CAP">
  <div style="text-align:center;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:700;letter-spacing:.07em;color:#fff;text-transform:uppercase;line-height:1.1;">CLUB ATLÉTICO PEÑAROL</div>
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.16em;color:#999;text-transform:uppercase;margin-top:5px;">Reporte de Entregas por Artículo</div>
    <div style="font-size:10px;color:#666;margin-top:6px;">${fecha} · ${artGroups.length} artículos</div>
  </div>
</div>
${blocksHtml}
<div style="border:1px solid #ddd;border-top:3px solid #f2cb12;border-radius:8px;margin-bottom:20px;box-shadow:0 1px 4px rgba(0,0,0,.08);break-inside:avoid;page-break-inside:avoid;">
  <div style="background:#1a1a1a;padding:12px 20px;display:flex;align-items:center;justify-content:space-between;">
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:15px;font-weight:700;color:#f2cb12;letter-spacing:.06em;text-transform:uppercase;">Total de Entregas</div>
    <div style="font-family:'Oswald',Arial,sans-serif;font-size:22px;font-weight:700;color:#f2cb12;">${totalEntregas} <span style="font-size:11px;font-weight:400;color:#888;letter-spacing:.08em;text-transform:uppercase;">unidades</span></div>
  </div>
  <table style="width:100%;border-collapse:collapse;font-size:13px;">
    <thead>
      <tr style="background:#f5f5f0;">
        <th style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:600;letter-spacing:.08em;color:#888;padding:7px 20px;text-align:left;border-bottom:2px solid #e0e0d8;">TALLE</th>
        <th style="font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:600;letter-spacing:.08em;color:#888;padding:7px 20px;text-align:right;border-bottom:2px solid #e0e0d8;">CANTIDAD</th>
      </tr>
    </thead>
    <tbody>
      ${talleSummary.map((r,i) => `<tr style="background:${i%2===0?'#fff':'#f2f2f2'};">
        <td style="font-weight:700;padding:7px 20px;letter-spacing:.05em;">${r.talle}</td>
        <td style="font-family:'Oswald',Arial,sans-serif;font-size:15px;font-weight:700;padding:7px 20px;text-align:right;">${r.qty}</td>
      </tr>`).join('')}
    </tbody>
  </table>
</div>
<div class="footer-fixed" style="position:fixed;bottom:0;left:0;right:0;padding:12px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:32px;width:auto;" alt="Club Atlético Peñarol">
</div>
<div style="margin-top:24px;padding-top:14px;border-top:1px solid #ddd;display:flex;justify-content:center;">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:32px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
  }
  const exportDescuentosPivot = async () => {
    const reposiciones = (db.reposiciones||[]).slice().sort((a,b)=>{
      const fa=a.fechaPartido||a.fecha||''; const fb=b.fechaPartido||b.fecha||''
      const toDate = s => { const n=normFecha(s)||''; const p=n.split('/'); return p.length===3?new Date(`${p[2]}-${p[1].padStart(2,'0')}-${p[0].padStart(2,'0')}`):new Date(0) }
      return toDate(fa)-toDate(fb)
    })
    const plantel = (db.plantel||[]).slice().sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Descuentos por Partido')
    const YELLOW = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
    const DARK   = {type:'pattern',pattern:'solid',fgColor:{argb:'FF121212'}}
    const LIGHT  = {type:'pattern',pattern:'solid',fgColor:{argb:'FFD9D9D9'}}
    const F_BOLD = {name:'Calibri',size:10,bold:true}
    const F_NORM = {name:'Calibri',size:10}
    const F_WITE = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFFFFF'}}
    const F_YWHI = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFD966'}}
    const CENTER = {horizontal:'center',vertical:'middle'}
    const LEFT   = {horizontal:'left',vertical:'middle'}
    const BORDER = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
    const s = (cell,fill,font,align) => { cell.fill=fill; cell.font=font; cell.alignment=align||CENTER; cell.border=BORDER }
    ws.columns = [{width:6},{width:24},...reposiciones.flatMap(()=>[{width:11},{width:9}])]
    // Fila 1: fechas
    s(ws.getCell(1,1),DARK,F_WITE); s(ws.getCell(1,2),DARK,F_WITE)
    reposiciones.forEach((rep,i)=>{
      const col=3+i*2
      ws.mergeCells(1,col,1,col+1)
      const c=ws.getCell(1,col); c.value=rep.fechaPartido||rep.fecha||'—'
      s(c,YELLOW,F_BOLD)
    })
    ws.getRow(1).height=18
    // Fila 2: rivales
    s(ws.getCell(2,1),DARK,F_WITE); s(ws.getCell(2,2),DARK,F_WITE)
    reposiciones.forEach((rep,i)=>{
      const col=3+i*2
      ws.mergeCells(2,col,2,col+1)
      const rival=(rep.concepto||'').replace(/^Reposici[oó]n\.?\s*(vs\.?\s*)?/i,'').trim()||rep.torneo||'—'
      const c=ws.getCell(2,col); c.value=rival; s(c,LIGHT,F_BOLD)
    })
    ws.getRow(2).height=18
    // Fila 3: cabeceras
    const r3=ws.getRow(3); r3.height=18
    const h3=[['N°',DARK,F_WITE,CENTER],['JUGADOR',DARK,F_WITE,LEFT]]
    h3.forEach(([val,fill,font,align],i)=>{ const c=r3.getCell(i+1); c.value=val; s(c,fill,font,align) })
    reposiciones.forEach((_,i)=>{
      ;['CAMISETA','SHORT'].forEach((h,j)=>{ const c=r3.getCell(3+i*2+j); c.value=h; s(c,YELLOW,F_BOLD) })
    })
    // Filas de jugadores
    plantel.forEach((j,rowIdx)=>{
      const r=ws.getRow(rowIdx+4); r.height=16
      const fill={type:'pattern',pattern:'solid',fgColor:{argb:rowIdx%2===0?'FFFFFFFF':'FFF9F9F7'}}
      const c1=r.getCell(1); c1.value=j.numero||''; s(c1,fill,F_NORM)
      const c2=r.getCell(2); c2.value=j.nombre||''; s(c2,fill,F_NORM,LEFT)
      reposiciones.forEach((rep,i)=>{
        const jj=(rep.jugadores||[]).find(x=>String(x.numero)===String(j.numero)||x.nombre===j.nombre)
        const cam=jj?Number(jj.cantCamiseta)||0:0
        const sht=jj?Number(jj.cantShort)||0:0
        const cCam=r.getCell(3+i*2); cCam.value=cam||''; s(cCam,fill,F_NORM)
        const cSht=r.getCell(4+i*2); cSht.value=sht||''; s(cSht,fill,F_NORM)
      })
    })
    // Fila TOTAL
    const totRow=ws.getRow(plantel.length+4); totRow.height=18
    ws.mergeCells(plantel.length+4,1,plantel.length+4,2)
    const tCell=totRow.getCell(1); tCell.value='TOTAL'; s(tCell,DARK,F_YWHI)
    reposiciones.forEach((rep,i)=>{
      const totCam=(rep.jugadores||[]).reduce((s,jj)=>s+(Number(jj.cantCamiseta)||0),0)
      const totSht=(rep.jugadores||[]).reduce((s,jj)=>s+(Number(jj.cantShort)||0),0)
      const cCam=totRow.getCell(3+i*2); cCam.value=totCam; s(cCam,DARK,F_YWHI)
      const cSht=totRow.getCell(4+i*2); cSht.value=totSht; s(cSht,DARK,F_YWHI)
    })
    const buf=await wb.xlsx.writeBuffer()
    const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    const url=URL.createObjectURL(blob)
    const a=document.createElement('a'); a.href=url; a.download='descuentos-por-partido.xlsx'; a.click()
    URL.revokeObjectURL(url)
  }
  const printRemito = (rep) => {
    const jugadores = (rep.jugadores||[]).filter(j => Number(j.cantCamiseta)>0 || Number(j.cantShort)>0)
    const totCam = jugadores.reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
    const totSht = jugadores.reduce((s,j)=>s+(Number(j.cantShort)||0),0)
    const torneo = [rep.torneo, rep.fechaTorneo!=null&&rep.fechaTorneo!=='' ? (rep.fechaTorneo==='Final'||rep.fechaTorneo==='NaN'||Number.isNaN(rep.fechaTorneo)?'Final':'Fecha '+rep.fechaTorneo) : null].filter(Boolean).join(' · ')
    const rows = jugadores.map((j,i) => {
      const isGolero = j.posicion==='Golero'
      const bg = isGolero ? '#e8f5e9' : (i%2===0 ? '#ffffff' : '#f9f9f7')
      return `<tr style="background:${bg}">
        <td style="text-align:center;font-weight:700">${j.numero||'—'}</td>
        <td style="font-weight:600">${j.nombre||'—'}</td>
        <td style="text-align:center;color:#666;font-size:11px">${j.posicion||'Jugador'}</td>
        <td style="text-align:center">${j.tipoCamiseta||'—'}</td>
        <td style="text-align:center">${j.talleCamiseta||'—'}</td>
        <td style="text-align:center;font-weight:700;font-size:15px">${Number(j.cantCamiseta)||0}</td>
        <td style="text-align:center">${j.talleShort||'—'}</td>
        <td style="text-align:center;font-weight:700;font-size:15px">${Number(j.cantShort)||0}</td>
      </tr>`
    }).join('')
    const html = `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8">
<title>Remito · ${rep.concepto}</title>
<link href="https://fonts.googleapis.com/css2?family=Oswald:wght@400;600;700&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:Calibri,Arial,sans-serif;font-size:13px;color:#111;background:#fff;padding:36px 40px 80px}
.no-print{text-align:right;margin-bottom:20px}
.no-print button{background:#121212;color:#f2cb12;border:none;padding:10px 24px;border-radius:6px;font-size:13px;font-weight:700;cursor:pointer;letter-spacing:.04em}
.header{display:flex;align-items:center;justify-content:space-between;border-bottom:2px solid #111;padding-bottom:14px;margin-bottom:22px}
.logo{display:flex;align-items:center;gap:14px}
.logo img{height:64px;width:auto}
.logo-text-name{font-family:'Oswald',Arial,sans-serif;font-size:20px;font-weight:700;letter-spacing:.06em;color:#111;text-transform:uppercase;line-height:1.1;-webkit-text-stroke:.4px #111}
.logo-text-sub{font-family:'Oswald',Arial,sans-serif;font-size:11px;font-weight:400;letter-spacing:.14em;color:#555;text-transform:uppercase;margin-top:5px}
.doc-footer{position:fixed;bottom:0;left:0;right:0;padding:14px 24px;border-top:1px solid #ddd;display:flex;justify-content:center;background:#fff}
.doc-info{text-align:right}
.doc-title{font-size:18px;font-weight:700;letter-spacing:.04em}
.doc-date{font-size:11px;color:#666;margin-top:3px}
.info-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:22px;padding:14px 16px;background:#fafaf7;border:1px solid #e0e0dc;border-radius:8px}
.info-item label{display:block;font-size:9.5px;font-weight:700;text-transform:uppercase;letter-spacing:.07em;color:#888;margin-bottom:2px}
.info-item span{font-size:13px;font-weight:600}
table{width:100%;border-collapse:collapse;margin-bottom:12px}
thead tr{background:#121212}
thead th{padding:9px 12px;text-align:left;color:#f2cb12;font-size:10px;font-weight:700;letter-spacing:.06em;text-transform:uppercase}
tbody tr:hover{background:#fffbea!important}
tbody td{padding:9px 12px;border-bottom:1px solid #eeeeea}
tfoot tr{background:#f2cb12}
tfoot td{padding:9px 12px;font-weight:700}
.totals-note{font-size:11.5px;color:#666;margin-bottom:36px;text-align:right}
.sigs{display:grid;grid-template-columns:1fr 1fr;gap:60px;margin-top:48px}
.sig{border-top:1.5px solid #333;padding-top:8px;text-align:center}
.sig-label{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.04em}
.sig-sub{font-size:10px;color:#888;margin-top:2px}
@media print{.no-print{display:none}body{padding:16px 20px 80px}}
</style></head><body>
<div class="no-print"><button onclick="window.print()">Imprimir / Guardar PDF</button></div>
<div class="header">
  <div class="logo">
    <img src="${window.location.origin}/escudo_blanco.png" alt="CAP">
    <div>
      <div class="logo-text-name">CLUB ATLÉTICO PEÑAROL</div>
      <div class="logo-text-sub">Entregas de indumentaria</div>
    </div>
  </div>
  <div class="doc-info">
    <div class="doc-title" style="font-family:'Oswald',Arial,sans-serif;font-size:18px;font-weight:600;letter-spacing:.04em;">REMITO DE ENVÍO</div>
    <div class="doc-date">Fecha de ingreso: ${rep.fecha||'—'}${rep.fechaPartido?' · Fecha partido: '+rep.fechaPartido:''}</div>
  </div>
</div>
<div class="info-grid">
  <div class="info-item" style="grid-column:1/3"><label>Concepto</label><span>${rep.concepto||'—'}</span></div>
  <div class="info-item"><label>Torneo</label><span>${torneo||'—'}</span></div>
  ${rep.tipoCamisetaJugador?`<div class="info-item"><label>Equipo Jugadores</label><span>${rep.tipoCamisetaJugador}</span></div>`:'<div></div>'}
  ${rep.tipoCamisetaGolero?`<div class="info-item"><label>Equipo Goleros</label><span>${rep.tipoCamisetaGolero}</span></div>`:'<div></div>'}
</div>
<table>
  <thead><tr>
    <th>Nº</th><th>Nombre</th><th>Posición</th><th>Tipo Camiseta</th>
    <th>Talle Cam.</th><th style="text-align:center">Camisetas</th>
    <th>Talle Short</th><th style="text-align:center">Shorts</th>
  </tr></thead>
  <tbody>${rows}</tbody>
  <tfoot><tr>
    <td colspan="5" style="text-align:right">TOTAL</td>
    <td style="text-align:center;font-size:15px">${totCam}</td>
    <td></td>
    <td style="text-align:center;font-size:15px">${totSht}</td>
  </tr></tfoot>
</table>
<div class="totals-note">${totCam+totSht} prenda${totCam+totSht!==1?'s':''} en total &nbsp;·&nbsp; ${totCam} camiseta${totCam!==1?'s':''} &nbsp;·&nbsp; ${totSht} short${totSht!==1?'s':''}</div>
<div class="sigs">
  <div class="sig"><div class="sig-label">Entregado por</div><div class="sig-sub">Firma y aclaración</div></div>
  <div class="sig"><div class="sig-label">Recibido por</div><div class="sig-sub">Firma y aclaración</div></div>
</div>
<div class="doc-footer">
  <img src="${window.location.origin}/logo_horizontal.png" style="height:36px;width:auto;" alt="Club Atlético Peñarol">
</div>
</body></html>`
    const win = window.open('','_blank')
    if (win) { win.document.write(html); win.document.close() }
  }

  const saveDisciplinaEdit = (deliveryId) => {
    if (!disciplinaEdit?.trim()) { showToast('Ingresá la disciplina.'); return }
    setDb(s => ({...s, deliveries:s.deliveries.map(d=>d.id===deliveryId?{...d,disciplina:disciplinaEdit.trim()}:d)}))
    setDisciplinaEdit(null)
    showToast('Disciplina actualizada.')
  }

  const toggleExcludePuma = (deliveryId) => {
    let newDbState = null
    setDb(s => {
      const r = {...s, deliveries:s.deliveries.map(d=>d.id===deliveryId?{...d,excludePuma:!d.excludePuma}:d)}
      newDbState = r; return r
    })
    setTimeout(() => { if (newDbState) saveToSupabase(newDbState) }, 0)
    showToast('Contrato Puma actualizado.')
  }
  const saveEditDelivery = async () => {
    if (!editDelivery?.persona?.trim()) { showToast('El nombre no puede estar vacío.'); return }
    const capturedLines = (editDelivery.lines || []).filter(l => l.qty > 0)
    if (capturedLines.length === 0) { showToast('La entrega debe tener al menos un artículo.'); return }
    const delId = editDelivery.id
    const { receptor, persona, fecha, paga, obs, toUser } = editDelivery
    const currentDel = db.deliveries.find(d => d.id === delId)
    if (!currentDel) { showToast('Error: entrega no encontrada. Recargá la página.'); return }
    const findArt = (arts, code, ubic) => {
      let a = arts.find(x => String(x.code) === String(code) && (!ubic || String(x.ubic) === String(ubic)))
      if (!a) a = arts.find(x => String(x.code) === String(code))
      return a
    }
    const articles = db.articles.map(a => ({...a, sizes: a.sizes.map(z => ({...z}))}))
    // Paso 1: restaurar stock de la entrega original
    currentDel.lines.forEach(l => {
      const a = findArt(articles, l.code, l.ubic)
      if (!a) return
      let z = a.sizes.find(x => x.talle === l.talle)
      if (!z) { z = {talle: l.talle, qty: 0}; a.sizes.push(z) }
      z.qty += l.qty
    })
    // Paso 2: descontar las cantidades nuevas
    capturedLines.forEach(l => {
      const a = findArt(articles, l.code, l.ubic)
      if (!a) return
      let z = a.sizes.find(x => x.talle === l.talle)
      if (!z) { z = {talle: l.talle, qty: 0}; a.sizes.push(z) }
      z.qty = Math.max(0, z.qty - l.qty)
    })
    const updatedPaga = receptor === 'Protocolo' ? paga : null
    const updatedMonto = receptor === 'Protocolo' && paga === 'si'
      ? capturedLines.reduce((sum, l) => { const art = findArt(articles, l.code, l.ubic); return sum + (art?.precio||0) * l.qty }, 0) * 0.5
      : null
    const newDetalle = 'Entrega a ' + persona.trim() + ' (' + receptor + ')'
    const newDb = {
      ...db,
      articles,
      deliveries: db.deliveries.map(d => {
        if (d.id !== delId) return d
        const newToUser = toUser || null
        const newStatus = newToUser ? (d.status === 'aceptado' && !d.toUser ? 'pendiente' : d.status) : (d.toUser && d.status === 'pendiente' ? 'aceptado' : d.status)
        return {...d, receptor, persona:persona.trim(), fecha, paga:updatedPaga, monto:updatedMonto, obs:obs?.trim()||undefined, lines:capturedLines, toUser:newToUser, status:newStatus, confirmedAt: newStatus==='aceptado'&&!d.confirmedAt ? fecha : d.confirmedAt}
      }),
      movimientos: db.movimientos.map(m => m.delId === delId ? {...m, detalle:newDetalle} : m)
    }
    setDb(newDb)
    const ok = await saveToSupabase(newDb)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setEditDelivery(null)
    showToast('Entrega actualizada.')
    // Enviar email si se asignó un usuario nuevo/diferente, o si cambiaron las líneas con usuario ya asignado
    const userChanged = toUser && toUser !== currentDel.toUser
    const linesChanged = JSON.stringify(capturedLines.map(l=>({code:l.code,talle:l.talle,qty:l.qty}))) !== JSON.stringify((currentDel.lines||[]).map(l=>({code:l.code,talle:l.talle,qty:l.qty})))
    if (toUser && (userChanged || linesChanged)) {
      const recipient = db.users.find(u => u.username === toUser)
      const recipientEmail = recipient?.email || (toUser.includes('@') ? toUser : null)
      if (recipientEmail) {
        avisar('/api/send-email', {
            to: recipientEmail,
            displayName: recipient?.displayName || toUser,
            lines: capturedLines.map(l => ({ name: l.name || l.code, talle: l.talle, qty: l.qty })),
            delId,
          })
        .then(r => r.json())
        .then(d => { if (d.ok) showToast('Email enviado a ' + recipientEmail); else showToast('Error al enviar email.') })
        .catch(() => showToast('No se pudo conectar con el servidor de email.'))
      }
    }
  }
  const saveRepConcepto = async () => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de guardar.'); return }
    if (!repConceptoEdit?.trim()) { showToast('El concepto no puede estar vacío.'); return }
    const nuevoConcepto = repConceptoEdit.trim()
    let newDbState = null
    setDb(s => {
      const oldRep = (s.reposiciones||[]).find(r=>r.id===repDetail.id)
      const repoAlertas = currentUser?.role === 'receptor_reposiciones' && oldRep && oldRep.concepto !== nuevoConcepto
        ? [{id:Date.now(), tipo:'editar', concepto:nuevoConcepto, detalle:`cambió el nombre de «${oldRep.concepto}» a «${nuevoConcepto}»`, por:currentUser?.displayName||session, fecha:today()}, ...(s.repoAlertas||[])]
        : (s.repoAlertas||[])
      const r = {...s, reposiciones:(s.reposiciones||[]).map(r=>r.id===repDetail.id?{...r,concepto:nuevoConcepto}:r), repoAlertas}
      newDbState=r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setRepDetail(p => ({...p, concepto:nuevoConcepto}))
    setRepConceptoEdit(null)
    showToast('Concepto actualizado.')
  }
  const saveRepObs = async () => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de guardar.'); return }
    const obs = (repObsEdit||'').trim() || null
    let newDbState = null
    setDb(s => { const r = {...s, reposiciones:(s.reposiciones||[]).map(r=>r.id===repDetail.id?{...r,observaciones:obs}:r)}; newDbState=r; return r })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setRepDetail(p => ({...p, observaciones:obs}))
    setRepObsEdit(null)
    showToast('Observaciones guardadas.')
  }
  const saveDescExtra = async () => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de guardar.'); return }
    if (!descExtraForm.jugadorNombre) { showToast('Seleccioná un jugador.'); return }
    const fecha = descExtraForm.fecha || today()
    let newDbState = null
    if (descExtraForm.id) {
      if (!descExtraForm.articulo) { showToast('Seleccioná una prenda.'); return }
      setDb(s => { const r = {...s, descExtras:(s.descExtras||[]).map(e=>e.id===descExtraForm.id?{...descExtraForm,fecha}:e)}; newDbState=r; return r })
    } else {
      const validas = (descExtraForm.prendas||[]).filter(p=>p.articulo&&p.precio>0)
      if (!validas.length) { showToast('Seleccioná al menos una prenda.'); return }
      const base = Date.now()
      const obs = descExtraForm.observaciones?.trim() || null
      const nuevos = validas.map((p,i)=>({id:base+i,fecha,jugadorNombre:descExtraForm.jugadorNombre,jugadorNumero:descExtraForm.jugadorNumero,articulo:p.articulo,precio:p.precio,cantidad:p.cantidad||1,estampado:p.estampado||0,observaciones:obs}))
      setDb(s => { const r = {...s, descExtras:[...(s.descExtras||[]), ...nuevos]}; newDbState=r; return r })
    }
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setDescExtraModal(false)
    showToast(descExtraForm.id ? 'Descuento actualizado.' : 'Descuento registrado.')
  }
  const deleteDescExtra = async (id) => {
    if (savesBlocked) { showToast('⚠ Hay cambios de otro usuario — sincronizá antes de continuar.'); return }
    let newDbState = null
    setDb(s => { const r = {...s, descExtras:(s.descExtras||[]).filter(e=>e.id!==id)}; newDbState=r; return r })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) showToast('Error al eliminar. Verificá la conexión.')
    else showToast('Descuento eliminado.')
  }
  const savePlantelJugador = async () => {
    if (!plantelForm.nombre.trim()) { showToast('Ingresá el nombre del jugador.'); return }
    let newDbState = null
    setDb(s => {
      const list = s.plantel || []
      let r
      if (plantelForm.id !== null) {
        r = {...s, plantel:list.map(j=>j.id===plantelForm.id?{...plantelForm}:j)}
      } else {
        const newId = list.length > 0 ? Math.max(...list.map(j=>j.id))+1 : 1
        r = {...s, plantel:[...list, {...plantelForm, id:newId}]}
      }
      newDbState=r; return r
    })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) { showToast('Error al guardar. Verificá la conexión e intentá de nuevo.'); return }
    setPlantelModal(false)
    showToast(plantelForm.id!==null ? 'Jugador actualizado.' : 'Jugador agregado al plantel.')
  }
  const updatePlayerTalles = (playerId, category, field, value) => {
    let newDbState = null
    setDb(s => { const r = {...s, plantel:s.plantel.map(j=>j.id===playerId?{...j,[category]:{...(j[category]||{}),[field]:value}}:j)}; newDbState=r; return r })
    saveToSupabase(newDbState || dbRef.current)
  }
  const mergeEntriesByUbic = (code, ubic) => {
    setDb(s => {
      const toMerge = s.articles.filter(a => a.code === code && a.ubic === ubic)
      if (toMerge.length < 2) return s
      const keeper = toMerge[0]
      const mergedSizes = TALLE_ORDER.map(t => {
        const qty = toMerge.reduce((sum, a) => sum + (a.sizes.find(z => z.talle === t)?.qty || 0), 0)
        const min = Math.max(...toMerge.map(a => a.sizes.find(z => z.talle === t)?.min || 0))
        return { talle: t, qty, min }
      }).filter(s => toMerge.some(a => a.sizes.find(z => z.talle === s.talle)))
      const photos = (() => { const e = toMerge.find(x => x.photos?.length || x.photo); return e ? (e.photos?.length ? e.photos : [e.photo]) : [] })()
      const removeIds = new Set(toMerge.slice(1).map(a => a.id))
      return {
        ...s,
        articles: s.articles
          .filter(a => !removeIds.has(a.id))
          .map(a => a.id === keeper.id ? { ...a, sizes: mergedSizes, photos } : a)
      }
    })
    showToast('Registros unificados.')
  }
  const deletePlantelJugador = async (id) => {
    let newDbState = null
    setDb(s => { const r = {...s, plantel:(s.plantel||[]).filter(j=>j.id!==id)}; newDbState=r; return r })
    const ok = await saveToSupabase(newDbState || dbRef.current)
    if (!ok) showToast('Error al eliminar. Verificá la conexión.')
    else showToast('Jugador eliminado.')
  }
  const utiFiltered = (db.camisetasUtileria || []).filter(c =>
    (!utiFilter      || c.competicion === utiFilter) &&
    (!utiFilterJugador || normStr(c.jugador||'').includes(normStr(utiFilterJugador.trim()))) &&
    (!utiFilterTipo  || c.tipo === utiFilterTipo) &&
    (!utiFilterTemp  || c.temporada === utiFilterTemp) &&
    (!utiFilterModelo|| c.modelo === utiFilterModelo) &&
    (!utiFilterUbic  || c.ubic === utiFilterUbic)
  )

  const receptorCards = RECEPTORES.map(name => {
    const ds = deliveries.filter(d => d.receptor===name && d.status !== 'pendiente_separar')
    const unidades = ds.reduce((s,d) => s+d.lines.reduce((x,l)=>x+l.qty,0),0)
    const monto = ds.reduce((s,d) => s+d.lines.reduce((x,l)=>{
      const art = articles.find(a=>a.code===l.code)
      return x+(art?.precio||0)*l.qty
    },0),0)
    return { name, ini:ini(name), count:ds.length, unidades, monto }
  })

  // selA: for modals that operate on a specific entry (selectedId)
  const selA = articles.find(a => a.id === selectedId)

  // selEntries: all entries for the selected code (for detail view)
  const selEntries = selectedCode ? articles.filter(a => a.code === selectedCode) : []

  let detail = null
  if(selEntries.length > 0) {
    const allSizesFlat = selEntries.flatMap(e => e.sizes)
    const tot = allSizesFlat.reduce((s, z) => s + z.qty, 0)
    const low = selEntries.some(e => isLow(e))
    const movs = movimientos.filter(m => m.code === selectedCode)
    const first = selEntries[0]
    const entriesDisplay = selEntries.map(entry => {
      const maxQ = Math.max(1, ...entry.sizes.map(s => s.qty))
      const ordered = [...entry.sizes].sort((a,b) => TALLE_ORDER.indexOf(a.talle) - TALLE_ORDER.indexOf(b.talle))
      const sizes = ordered.map(s => {
        const sLow = (s.min||0) > 0 && s.qty <= (s.min||0)
        return { ...s, isLow: sLow, pct: Math.round(s.qty / maxQ * 100) }
      })
      return { ...entry, sizes, ubic: entry.ubic || '—' }
    })
    detail = {
      ...first,
      entries: entriesDisplay,
      total: tot,
      totalFmt: fmt(tot),
      low,
      ubic: selEntries.map(e => e.ubic || '—').join(' · '),
      movs,
      noMovs: movs.length === 0,
      photos: (() => { const e = selEntries.find(x => x.photos?.length || x.photo); return e ? (e.photos?.length ? e.photos : [e.photo]) : [] })(),
    }
  }

  // nd derived
  const ndUbics = nd.cCode ? [...new Set(db.articles.filter(a => a.code === nd.cCode).map(a => a.ubic).filter(Boolean))] : []
  const ndHasMultiUbic = ndUbics.length > 1
  const effectiveUbic = nd.cUbic || (ndUbics.length === 1 ? ndUbics[0] : '')
  const ndArts = nd.cCode ? db.articles.filter(a => a.code === nd.cCode && (!effectiveUbic || a.ubic === effectiveUbic)) : []
  const ndA = ndArts[0] || null
  const ndTalleOptions = ndArts.length > 0
    ? TALLE_ORDER.map(t => ({ value:t, qty: ndArts.reduce((s,a) => s+(a.sizes.find(z=>z.talle===t)?.qty||0), 0) })).filter(s=>s.qty>0).map(s=>({value:s.value,label:s.value+' ('+s.qty+' disp.)'}))
    : []
  let stockHint = ''
  if(nd.cCode && nd.cTalle && ndArts.length > 0) { const qty=ndArts.reduce((s,a)=>s+(a.sizes.find(z=>z.talle===nd.cTalle)?.qty||0),0); if(qty>0) stockHint='Disponible: '+qty+' u. en talle '+nd.cTalle+(effectiveUbic?' · Ubic. '+effectiveUbic:'') }
  const ndTotal = nd.lines.reduce((s,l) => s+l.qty, 0)
  const ndTotalQty = nd.lines.reduce((s,l) => s + l.qty, 0)
  const ndEstampado = nd.receptor === 'Protocolo' && nd.paga === 'si'
    ? (nd.estampados||[]).reduce((sum,e) => sum + String(e.numero||'').replace(/\D/g,'').length*180 + (e.nombre?200:0), 0)
    : 0
  const ndMonto = nd.receptor === 'Protocolo' && nd.paga === 'si'
    ? nd.lines.reduce((s,l) => { const art=articles.find(a=>a.code===l.code); return s+(art?.precio||0)*l.qty }, 0) * 0.5 + ndEstampado
    : 0
  const ndOk = nd.persona && nd.persona.trim() && nd.receptor && nd.lines.length > 0 && (nd.receptor !== 'Deportes Anexos' || nd.disciplina.trim())

  const repTalleOptions = selA ? selA.sizes.map(s => ({value:s.talle, label:s.talle})) : []
  const ajTalleOptions = selA ? selA.sizes.map(s => ({value:s.talle, label:s.talle+' (sistema: '+s.qty+')'})) : []

  const ndIsDev = nd.mode === 'devolucion'

  if(!session) return (
    <div style={{display:'flex',alignItems:'center',justifyContent:'center',minHeight:'100dvh',background:'#121212',flexDirection:'column',padding:20,overflowY:'auto'}}>
      <div style={{background:'#1a1a1a',borderRadius:12,padding:'36px 32px',width:'100%',maxWidth:420,boxShadow:'0 20px 60px rgba(0,0,0,.5)'}}>
        <div style={{display:'flex',flexDirection:'column',alignItems:'center',marginBottom:28}}>
          <img src="/escudo.png" alt="Peñarol" style={{height:56,marginBottom:14}} />
          <div style={{fontFamily:'Oswald,sans-serif',fontSize:18,color:'#f2cb12',letterSpacing:'.05em'}}>INDUMENTARIA PEÑAROL</div>
        </div>

        {/* Tabs login / registro — oculto en vistas auxiliares */}
        {(loginView === 'login' || loginView === 'register') && (
          <div style={{display:'flex',borderBottom:'1px solid #2a2a2a',marginBottom:24}}>
            {[['login','Ingresar'],['register','Registrarse']].map(([v,label]) => (
              <button key={v} onClick={()=>setLoginView(v)} style={{flex:1,padding:'10px 0',background:'none',border:'none',cursor:'pointer',fontWeight:700,fontSize:13,color:loginView===v?'#f2cb12':'#8a8a82',borderBottom:loginView===v?'2px solid #f2cb12':'2px solid transparent',transition:'all .15s'}}>
                {label}
              </button>
            ))}
          </div>
        )}

        {loginView === 'login' && (
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>CORREO / USUARIO</label>
              <input className="field-input" value={loginForm.user} onChange={e=>setLoginForm(p=>({...p,user:e.target.value,err:''}))} onKeyDown={e=>e.key==='Enter'&&doLogin()} placeholder="usuario o correo" autoComplete="username" />
            </div>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>CONTRASEÑA</label>
              <input className="field-input" type="password" value={loginForm.pass} onChange={e=>setLoginForm(p=>({...p,pass:e.target.value,err:''}))} onKeyDown={e=>e.key==='Enter'&&doLogin()} placeholder="••••••••" autoComplete="current-password" />
            </div>
            {loginForm.ok && !loginForm.err && <div style={{fontSize:12.5,color:'#5fce8f',fontWeight:600}}>{loginForm.ok}</div>}
            {loginForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{loginForm.err}</div>}
            <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',marginTop:4,height:44}} onClick={doLogin}>Ingresar</button>
            <button onClick={()=>{setLoginView('forgot');setForgotForm({email:'',newPass:'',newPass2:'',step:1,err:''})}} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:12,marginTop:4,padding:0,textDecoration:'underline'}}>¿Olvidaste tu contraseña?</button>
          </div>
        )}

        {loginView === 'recovery' && (
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <div style={{fontSize:15,color:'#fff',fontWeight:700}}>Elegí tu contraseña nueva</div>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>CONTRASEÑA NUEVA</label>
              <input className="field-input" type="password" autoComplete="new-password" value={forgotForm.newPass} onChange={e=>setForgotForm(p=>({...p,newPass:e.target.value,err:''}))} placeholder="Mín. 6 caracteres" />
            </div>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>REPETIR CONTRASEÑA</label>
              <input className="field-input" type="password" autoComplete="new-password" value={forgotForm.newPass2} onChange={e=>setForgotForm(p=>({...p,newPass2:e.target.value,err:''}))} onKeyDown={e=>e.key==='Enter'&&doForgotStep2()} placeholder="••••••••" />
            </div>
            {forgotForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{forgotForm.err}</div>}
            <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',height:44}} onClick={doForgotStep2}>Guardar contraseña</button>
            <button onClick={salirDelEnlace} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:12,padding:0,textDecoration:'underline'}}>Volver al inicio de sesión</button>
          </div>
        )}
        {loginView === 'email' && (
          <div style={{display:'flex',flexDirection:'column',gap:14,textAlign:'center'}}>
            <div style={{fontSize:15,color:'#fff',fontWeight:700}}>Confirmá tu correo</div>
            <div style={{fontSize:13,color:'#8a8a82',lineHeight:1.5}}>Es el último paso para activar tu cuenta.</div>
            {forgotForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{forgotForm.err}</div>}
            <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',height:44}} onClick={doConfirmarCorreo}>Confirmar mi correo</button>
            <button onClick={salirDelEnlace} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:12,padding:0,textDecoration:'underline'}}>Volver al inicio de sesión</button>
          </div>
        )}
        {loginView === 'forgot' && (
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            {forgotForm.step === 1 && (<>
              <div style={{fontSize:13,color:'#8a8a82',marginBottom:2}}>Ingresá el correo con el que te registraste.</div>
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>CORREO ELECTRÓNICO</label>
                <input className="field-input" type="email" value={forgotForm.email} onChange={e=>setForgotForm(p=>({...p,email:e.target.value,err:''}))} onKeyDown={e=>e.key==='Enter'&&conEspera(doForgotStep1)} placeholder="correo@ejemplo.com" autoComplete="email" />
              </div>
              {forgotForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{forgotForm.err}</div>}
              <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',height:44,opacity:enviando?.6:1}} disabled={enviando} onClick={()=>conEspera(doForgotStep1)}>{enviando ? 'Enviando…' : 'Enviar link de recuperación'}</button>
            </>)}
            {forgotForm.step === 2 && (
              <div style={{textAlign:'center',padding:'16px 0'}}>
                <div style={{fontSize:28,marginBottom:8}}>📬</div>
                <div style={{fontSize:15,color:'#ccc',fontWeight:600,marginBottom:8}}>Revisá tu correo</div>
                <div style={{fontSize:13,color:'#8a8a82',lineHeight:1.5}}>Si hay una cuenta con ese correo, te llega un enlace a <b style={{color:'#ddd'}}>{forgotForm.email}</b>.<br/>Puede tardar un par de minutos. Abrilo y elegí tu contraseña nueva. Revisá también el correo no deseado.</div>
              </div>
            )}
            <button onClick={()=>setLoginView('login')} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:12,padding:0,textDecoration:'underline'}}>Volver al inicio de sesión</button>
          </div>
        )}

        {loginView === 'register' && (
          <div style={{display:'flex',flexDirection:'column',gap:12}}>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>NOMBRE COMPLETO</label>
              <input className="field-input" value={regForm.displayName} onChange={e=>setRegForm(p=>({...p,displayName:e.target.value,err:''}))} placeholder="Ej. Juan García" />
            </div>
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>CORREO ELECTRÓNICO</label>
              <input className="field-input" type="email" value={regForm.email} onChange={e=>setRegForm(p=>({...p,email:e.target.value,err:''}))} placeholder="correo@ejemplo.com" autoComplete="email" />
            </div>
            <div className="form-cols-2">
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>TELÉFONO</label>
                <input className="field-input" type="tel" value={regForm.telefono} onChange={e=>setRegForm(p=>({...p,telefono:e.target.value,err:''}))} placeholder="09X XXX XXX" />
              </div>
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>CARGO</label>
                <select className="field-input" value={regForm.cargo} onChange={e=>setRegForm(p=>({...p,cargo:e.target.value,err:''}))}>
                  <option value="">Seleccioná tu cargo…</option>
                  {CARGOS_REG.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>
            </div>
            {!CARGOS_SIN_SECTOR.includes(regForm.cargo) && (
            <div className="form-group">
              <label className="field-label" style={{color:'#8a8a82'}}>SECTOR</label>
              <select className="field-input" value={regForm.categoria} onChange={e=>setRegForm(p=>({...p,categoria:e.target.value,division:'',err:''}))}>
                <option value="">Seleccioná tu sector…</option>
                {OCUPACIONES.map(o => <option key={o} value={o}>{o}</option>)}
              </select>
            </div>
            )}
            {!CARGOS_SIN_SECTOR.includes(regForm.cargo) && ['Juveniles','Juveniles Femenino'].includes(regForm.categoria) && regForm.cargo !== 'Coordinación' && (
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>DIVISIÓN</label>
                <select className="field-input" value={regForm.division} onChange={e=>setRegForm(p=>({...p,division:e.target.value,err:''}))}>
                  <option value="">Seleccioná tu división…</option>
                  {(regForm.categoria === 'Juveniles Femenino' ? DIVISIONES_FEM : DIVISIONES).map(d => <option key={d} value={d}>{d}</option>)}
                </select>
              </div>
            )}
            <div className="form-cols-2">
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>CONTRASEÑA</label>
                <input className="field-input" type="password" value={regForm.pass} onChange={e=>setRegForm(p=>({...p,pass:e.target.value,err:''}))} placeholder="Mín. 6 caracteres" />
              </div>
              <div className="form-group">
                <label className="field-label" style={{color:'#8a8a82'}}>REPETIR CONTRASEÑA</label>
                <input className="field-input" type="password" value={regForm.pass2} onChange={e=>setRegForm(p=>({...p,pass2:e.target.value,err:''}))} placeholder="••••••••" />
              </div>
            </div>
            {regForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{regForm.err}</div>}
            <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',marginTop:4,height:44,opacity:enviando?.6:1}} disabled={enviando} onClick={()=>conEspera(doRegister)}>{enviando ? 'Creando cuenta…' : 'Crear cuenta'}</button>
          </div>
        )}

        {loginView === 'registered' && (
          <div style={{display:'flex',flexDirection:'column',alignItems:'center',gap:18,padding:'8px 0 4px'}}>
            <div style={{width:56,height:56,borderRadius:'50%',background:'#1e3a2e',display:'flex',alignItems:'center',justifyContent:'center',fontSize:26}}>✓</div>
            <div style={{textAlign:'center'}}>
              <div style={{fontWeight:700,fontSize:15,color:'#fff',marginBottom:6}}>Cuenta creada</div>
              <div style={{fontSize:13,color:'#8a8a82',lineHeight:1.5}}>Te enviamos un correo para confirmarla; puede tardar un par de minutos.<br/>Tocá el enlace y después ingresá con tu correo y contraseña.</div>
            </div>
            <button className="btn btn-yellow" style={{width:'100%',justifyContent:'center',height:44}} onClick={()=>setLoginView('login')}>Volver al inicio de sesión</button>
          </div>
        )}
      </div>
    </div>
  )

  if (loading) return (
    <div style={{display:'flex',alignItems:'center',justifyContent:'center',height:'100dvh',flexDirection:'column',gap:16,background:'#121212'}}>
      <img src="/escudo.png" alt="Peñarol" style={{height:64,opacity:.9}} />
      <div style={{color:'#f2cb12',fontFamily:'Oswald,sans-serif',fontSize:14,letterSpacing:'.1em'}}>CARGANDO…</div>
    </div>
  )

  if (loadError) {
    const localBackup = (() => { try { return JSON.parse(localStorage.getItem('penarol_inv_backup')) } catch { return null } })()
    return (
      <div style={{display:'flex',alignItems:'center',justifyContent:'center',height:'100dvh',flexDirection:'column',gap:16,background:'#121212',padding:32,textAlign:'center'}}>
        <img src="/escudo.png" alt="Peñarol" style={{height:56,opacity:.7}} />
        <div style={{color:'#e8a000',fontFamily:'Oswald,sans-serif',fontSize:16,letterSpacing:'.05em'}}>ERROR AL CONECTAR CON EL SERVIDOR</div>
        <div style={{color:'#8a8a82',fontSize:13,maxWidth:320,lineHeight:1.6}}>No se pudo cargar la base de datos. Verificá tu conexión a internet o que Supabase esté activo.</div>
        <button onClick={() => { setLoadError(false); setLoading(true); loadFromSupabase().then(data => { if (data) { if (data._maxUpdatedAt) ownSaveTimestamp = data._maxUpdatedAt; const { _maxUpdatedAt, ...rest } = data; setDb({...rest, articles: removeZeroStock(rest.articles || [])}); saveEnabled.current = true; setSaveStatus('saved'); } else { setLoadError(true); } setLoading(false); }) }} style={{background:'#f2cb12',color:'#1a1a12',border:'none',borderRadius:8,padding:'10px 28px',fontWeight:700,fontSize:14,cursor:'pointer',fontFamily:'Oswald,sans-serif',letterSpacing:'.05em'}}>REINTENTAR</button>
        {localBackup && <button onClick={() => { const {data, ts} = localBackup; setDb({...data, articles: removeZeroStock(data.articles || [])}); saveEnabled.current = true; setSaveStatus('error'); setLoadError(false); setLoading(false); showToast('Datos locales restaurados. Presioná ↺ cuando vuelva la conexión.') }} style={{background:'none',color:'#8a8a82',border:'1px solid #333',borderRadius:8,padding:'8px 20px',fontSize:13,cursor:'pointer'}}>
          USAR DATOS LOCALES ({new Date(localBackup.ts).toLocaleTimeString('es-UY', {hour:'2-digit',minute:'2-digit'})})
        </button>}
        <button onClick={doLogout} style={{background:'none',color:'#8a8a82',border:'none',fontSize:13,cursor:'pointer',textDecoration:'underline'}}>Cerrar sesión</button>
      </div>
    )
  }

  // ---- Vista del receptor ----
  if (isReceptor) {
    const myDeliveries = db.deliveries.filter(d => d.toUser === session)
    const pendientes = myDeliveries.filter(d => (d.status||'aceptado') === 'pendiente')
    const historial  = myDeliveries.filter(d => (d.status||'aceptado') !== 'pendiente')
    const rCodeName  = db.articles.reduce((acc, a) => { acc[a.code] = a.name; return acc }, {})
    return (
      <div className="app-shell">
        {syncBanner && (
          <div style={{position:'fixed',top:0,left:0,right:0,zIndex:9999,background:'#e8a000',color:'#1a1a1a',display:'flex',alignItems:'center',justifyContent:'center',gap:12,padding:'9px 16px',fontSize:13,fontWeight:600,boxShadow:'0 2px 8px rgba(0,0,0,.3)'}}>
            <span>⚠ Otro usuario hizo cambios — tus cambios <strong>no se están guardando</strong>. Sincronizá para continuar.</span>
            <button onClick={doLoadSync} style={{background:'#1a1a1a',color:'#f2cb12',border:'none',borderRadius:6,padding:'4px 14px',cursor:'pointer',fontSize:12,fontWeight:700}}>Sincronizar ahora</button>
            <button onClick={dismissSyncBanner} title="Ignorar y continuar guardando" style={{background:'none',border:'none',color:'#1a1a1a',cursor:'pointer',fontSize:18,lineHeight:1,padding:'0 2px'}}>✕</button>
          </div>
        )}
        <div className={`mobile-overlay${sidebarOpen?' open':''}`} onClick={() => setSidebarOpen(false)} />

        <aside className={`sidebar${sidebarOpen?' open':''}`}>
          <div className="sidebar-logo">
            <img src="/escudo_marca.png" alt="Club Atlético Peñarol" />
            <div className="sidebar-logo-text">
              <div className="name">CLUB ATLÉTICO PEÑAROL</div>
              <div className="sub">INDUMENTARIA</div>
            </div>
          </div>
          <nav className="sidebar-nav">
            <button className={`nav-item${receptorTab==='entregas'?' active':''}`} onClick={() => { setReceptorTab('entregas'); setSidebarOpen(false) }}>
              <span className="nav-dot" />MIS ENTREGAS
            </button>
            {isReceptorReposiciones && (
              <button className={`nav-item${receptorTab==='reposiciones'?' active':''}`} onClick={() => { setReceptorTab('reposiciones'); setSidebarOpen(false) }}>
                <span className="nav-dot" />REPOSICIONES
              </button>
            )}
            {isReceptorReposiciones && (
              <button className={`nav-item${receptorTab==='extras'?' active':''}`} onClick={() => { setReceptorTab('extras'); setSidebarOpen(false) }}>
                <span className="nav-dot" />DESC. EXTRAS{(db.descExtras||[]).length>0?` (${(db.descExtras||[]).length})`:''}
              </button>
            )}
            {isReceptorReposiciones && <button className={`nav-item${receptorTab==='plantel'?' active':''}`} onClick={() => { setReceptorTab('plantel'); setSidebarOpen(false) }}>
              <span className="nav-dot" />PLANTEL
            </button>}
          </nav>
          <div style={{flex:1}} />
          <div className="sidebar-user" style={{flexDirection:'column',gap:10}}>
            <div style={{display:'flex',alignItems:'center',gap:11,minWidth:0}}>
              <div className="user-avatar">{ini(currentUser?.displayName||session||'')}</div>
              <div style={{flex:1,minWidth:0}}>
                <div className="user-name" style={{overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{currentUser?.displayName||session}</div>
                <div className="user-role">{ROLE_LABELS[currentUser?.role]||currentUser?.role}</div>
              </div>
            </div>
            <div style={{display:'flex',justifyContent:'flex-end',gap:2}}>
              <button title="Sincronizar" onClick={() => { if (!puedeGuardar) { doLoadSync(); return } setSaveStatus('saving'); showToast('Guardando…'); saveToSupabase(db, true).then(ok => { if (ok) { setSaveStatus('saved'); showToast('Datos sincronizados.') } else { setSaveStatus('error'); showToast(savesBlocked ? 'Sincronizá primero — hay cambios de otro usuario.' : 'Error al sincronizar. Verificá la conexión.') } }) }} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:18,padding:'0 6px'}}>↺</button>
              <button title="Cambiar contraseña" onClick={()=>{setChangePassForm({current:'',newPass:'',newPass2:'',err:''});setModal('cambiar-pass')}} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:16,padding:'0 6px'}}>🔑</button>
              <button title="Cerrar sesión" onClick={doLogout} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:18,padding:'0 6px'}}>⏻</button>
            </div>
          </div>
        </aside>

        <div className="main-area">
          <header className="topbar">
            <button className="hamburger" onClick={() => setSidebarOpen(o=>!o)} aria-label="Menú">
              <span/><span/><span/>
            </button>
            <div className="topbar-title">
              {{'entregas':'MIS ENTREGAS','reposiciones':'REPOSICIONES','plantel':'PLANTEL'}[receptorTab]}
            </div>
          </header>
          <div className="content">

        {receptorTab === 'reposiciones' && isReceptorReposiciones && (
          <div style={{display:'flex',flexDirection:'column',gap:10}}>
            {(() => {
              const totalCamTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantCamiseta)||0),0),0)
              const totalShtTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantShort)||0),0),0)
              const totalEquipos  = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
              const totalShorts   = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
              const totalExtras   = (db.descExtras||[]).reduce((acc,e)=>acc+(e.cantidad||1),0)
              const totalDinero   = totalEquipos * PRECIO_CAMISETA + totalShorts * PRECIO_SHORT
              const mesActualKey  = cicloKey(today())
              const repsDelMesActual = (db.reposiciones||[]).filter(r => cicloKey(r.fechaPartido||r.fecha||'') === mesActualKey)
              const totalEquiposMes = repsDelMesActual.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
              const totalShortsMes  = repsDelMesActual.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
              const totalExtrasCountMes = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKey).reduce((acc,e)=>acc+(e.cantidad||1),0)
              const totalExtrasMes  = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKey).reduce((acc,e)=>acc+e.precio*(e.cantidad||1)+(e.estampado||0),0)
              const totalDineroMes  = totalEquiposMes * PRECIO_CAMISETA + totalShortsMes * PRECIO_SHORT + totalExtrasMes
              return (
                <div style={{display:'flex',alignItems:'flex-start',gap:12,flexWrap:'wrap'}}>
                  <div className="kpi-card" style={{alignSelf:'flex-start',cursor:'pointer',background:'#D6D6D0',border:'1px solid #121212'}} onClick={()=>setRepResumen('ambos')}>
                    <div className="kpi-label">INDUMENTARIA A DESCONTAR {['','ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'][Number(mesActualKey.split('/')[0])]}</div>
                    <div style={{display:'flex',alignItems:'flex-end',gap:24,marginTop:6}}>
                      <div><div className="kpi-value">{totalEquiposMes}</div><div className="kpi-sub">camisetas →</div></div>
                      <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/>
                      <div><div className="kpi-value">{totalShortsMes}</div><div className="kpi-sub">shorts →</div></div>
                      <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/><div><div className="kpi-value">{totalExtrasCountMes}</div><div className="kpi-sub">extras →</div></div>
                    </div>
                  </div>
                  <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer',background:'#121212',color:'#f2cb12'}} onClick={()=>{ setResumenMesSel(mesActualKey); setRepResumen('ambos') }}>
                    <div className="kpi-label" style={{color:'#f2cb12'}}>DESCUENTOS {['','ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'][Number(mesActualKey.split('/')[0])]}</div>
                    <div className="kpi-value" style={{color:'#f2cb12'}}>$ {totalDineroMes.toLocaleString('es-UY')}</div>
                    <div className="kpi-sub" style={{color:'#f2cb12'}}>ver detalle →</div>
                  </div>
                  <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setReceptorTab('plantel')}>
                    <div className="kpi-label">PLANTEL</div>
                    <div className="kpi-value">{(db.plantel||[]).filter(j=>j.nombre.trim().toLowerCase()!=='libre').length}</div>
                    <div className="kpi-sub">jugadores registrados →</div>
                  </div>
                  <div style={{display:'flex',flexDirection:'column',gap:8,alignSelf:'flex-start'}}>
                    <button className="btn btn-dark" onClick={openRepModal} disabled={!(db.plantel||[]).length} style={{opacity:(db.plantel||[]).length?1:0.5,cursor:(db.plantel||[]).length?'pointer':'not-allowed'}}>+ Nueva reposición</button>
                    <button className="btn btn-dark" onClick={()=>{setDescExtraForm({jugadorNombre:'',jugadorNumero:'',jugadorLibre:false,fecha:'',prendas:[{articulo:'',precio:0,cantidad:1,estampado:0}]});setDescExtraModal(true)}}>+ Descuento</button>
                  </div>
                </div>
              )
            })()}
            {!(db.plantel||[]).length && (
              <div style={{fontSize:13,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:8,padding:'10px 14px'}}>
                Configurá el plantel primero para poder registrar reposiciones.
              </div>
            )}
            {(db.reposiciones||[]).length === 0
              ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>No hay reposiciones registradas aún.</div>
              : (() => {
                const torneos = [...new Set((db.reposiciones||[]).map(r=>r.torneo).filter(Boolean))]
                const filtered = (db.reposiciones||[]).filter(r => !repFilterTorneo || r.torneo === repFilterTorneo)
                return (
                  <>
                    {torneos.length > 0 && (
                      <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
                        <button className={`chip${repFilterTorneo===''?' active':''}`} onClick={() => setRepFilterTorneo('')}>Todos</button>
                        {torneos.map(t => (
                          <button key={t} className={`chip${repFilterTorneo===t?' active':''}`} onClick={() => setRepFilterTorneo(t)}>{t}</button>
                        ))}
                      </div>
                    )}
                    <div className="card" style={{padding:0,overflow:'hidden'}}>
                      <div className="table-header" style={{gridTemplateColumns:'110px 1fr 32px 70px 70px 120px 36px'}}>
                        <div>FECHA</div><div>CONCEPTO</div><div style={{textAlign:'center'}}>OBS.</div><div style={{textAlign:'right'}}>CAM.</div><div style={{textAlign:'right'}}>SHT.</div><div style={{textAlign:'right'}}>DESCUENTOS</div><div/>
                      </div>
                      {filtered.length === 0
                        ? <div style={{color:'#8a8a82',fontSize:13,textAlign:'center',padding:'24px 0'}}>Sin reposiciones para este torneo.</div>
                        : filtered.map(r => {
                          const totCam = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
                          const totSht = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
                          const equipoStr = [r.tipoCamisetaJugador, r.tipoCamisetaGolero].filter(Boolean).join(' / ')
                          const totalDesc = (r.jugadores||[]).reduce((s,j)=>s+getDescCam(j)*PRECIO_CAMISETA+getDescSht(j)*PRECIO_SHORT, 0)
                          const _isFinal = r.fechaTorneo!=null&&r.fechaTorneo!==''&&(r.fechaTorneo==='Final'||r.fechaTorneo==='NaN'||Number.isNaN(r.fechaTorneo))
                          const torneoStr = [_isFinal?'Final':null, r.torneo, !_isFinal&&r.fechaTorneo!=null&&r.fechaTorneo!==''?'F.'+r.fechaTorneo:null].filter(Boolean).join(' ')
                          return (
                          <div key={r.id} className="table-row" style={{gridTemplateColumns:'110px 1fr 32px 70px 70px 120px 36px',cursor:'pointer',padding:'10px 20px'}} onClick={() => setRepDetail(r)}>
                            <div>
                              <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:12,color:'#1a1a1a',fontWeight:700}}>{r.fecha}</div>
                              {r.fechaPartido && <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11,color:'#1a1a1a',marginTop:2}}>P: {r.fechaPartido}</div>}
                            </div>
                            <div style={{minWidth:0}}>
                              <div style={{fontWeight:600,fontSize:13,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>
                                {r.concepto}{torneoStr ? <span style={{fontWeight:400}}> — {torneoStr}</span> : ''}
                              </div>
                              {equipoStr && <div style={{fontSize:11,color:'#8a8a82',marginTop:2}}>{equipoStr}</div>}
                            </div>
                            <div style={{textAlign:'center'}}>{r.observaciones ? <span title={r.observaciones} style={{fontSize:15,color:'#8a8a82',cursor:'help'}}>ℹ</span> : null}</div>
                            <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:totCam>0?'#1a1a1a':'#ccc'}}>{totCam>0?totCam:'—'}</div>
                            <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:totSht>0?'#1a1a1a':'#ccc'}}>{totSht>0?totSht:'—'}</div>
                            <div style={{textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontSize:12,color:totalDesc>0?'#1a1a1a':'#ccc'}}>{totalDesc>0?'$'+totalDesc.toLocaleString('es-UY'):'—'}</div>
                            <div style={{textAlign:'right',color:'#8a8a82',fontSize:18,lineHeight:1}}>›</div>
                          </div>
                          )
                        })
                      }
                    </div>
                  </>
                )
              })()
            }
          </div>
        )}

        {receptorTab === 'entregas' && (
        <div style={{maxWidth:680,display:'flex',flexDirection:'column',gap:28}}>

          {/* Pendientes */}
          <div>
            <div style={{fontFamily:'Oswald,sans-serif',fontSize:13,color:'#8a8a82',letterSpacing:'.08em',marginBottom:14}}>PENDIENTES DE CONFIRMACIÓN</div>
            {pendientes.length === 0 && (
              <div style={{background:'#fff',borderRadius:12,padding:'20px 20px',textAlign:'center',color:'#8a8a82',fontSize:13.5,border:'1px solid #E7E7E3'}}>Sin entregas pendientes.</div>
            )}
            {pendientes.map(d => (
              <div key={d.id} style={{background:'#fff',borderRadius:12,border:'1px solid #E7E7E3',marginBottom:12,overflow:'hidden',boxShadow:'0 1px 4px rgba(0,0,0,.06)'}}>
                <div style={{padding:'14px 18px',borderBottom:'1px solid #F0F0EC',display:'flex',alignItems:'center',gap:12}}>
                  <span style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12',borderRadius:6,padding:'2px 9px',fontSize:12,fontWeight:700}}>Pendiente</span>
                  <span style={{fontSize:12.5,color:'#8a8a82',fontFamily:'IBM Plex Mono,monospace'}}>{d.fecha}</span>
                  <span style={{fontSize:12.5,color:'#6a6a62',flex:1,textAlign:'right'}}>{d.receptor}</span>
                </div>
                <div style={{padding:'14px 18px'}}>
                  {d.lines.map((l,i) => (
                    <div key={i} style={{display:'flex',alignItems:'center',gap:10,padding:'5px 0',borderBottom:i<d.lines.length-1?'1px solid #F5F5F0':'none'}}>
                      <span style={{flex:1,fontWeight:600,fontSize:13.5}}>{rCodeName[l.code]||l.code}</span>
                      <span style={{fontSize:12.5,color:'#6a6a62'}}>Talle {l.talle}</span>
                      <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13.5}}>×{l.qty}</span>
                    </div>
                  ))}
                </div>
                <div style={{padding:'12px 18px',borderTop:'1px solid #F0F0EC',display:'flex',gap:10}}>
                  <button onClick={() => receptorAceptar(d.id)} style={{flex:1,background:'#2e9b5e',color:'#fff',border:'none',borderRadius:8,padding:'10px 0',fontWeight:700,fontSize:14,cursor:'pointer'}}>✓ Aceptar</button>
                  <button onClick={() => setRechazarModal({ delId: d.id, motivo: '' })} style={{flex:1,background:'#C2473D',color:'#fff',border:'none',borderRadius:8,padding:'10px 0',fontWeight:700,fontSize:14,cursor:'pointer'}}>✕ Rechazar</button>
                </div>
              </div>
            ))}
          </div>

          {/* Historial */}
          <div>
            <div style={{fontFamily:'Oswald,sans-serif',fontSize:13,color:'#8a8a82',letterSpacing:'.08em',marginBottom:14}}>HISTORIAL</div>
            {historial.length === 0 && (
              <div style={{background:'#fff',borderRadius:12,padding:'20px 20px',textAlign:'center',color:'#8a8a82',fontSize:13.5,border:'1px solid #E7E7E3'}}>Sin entregas en el historial.</div>
            )}
            {historial.map(d => {
              const st = d.status || 'aceptado'
              const stColor = st==='aceptado'?'#2e9b5e':st==='pendiente_separar'?'#B45309':'#C2473D'
              const stBg    = st==='aceptado'?'#EDF7F2':st==='pendiente_separar'?'#FFF3E0':'#FBEAE8'
              const stLabel = st==='aceptado'?'Aceptado':st==='pendiente_separar'?'Pend. separar':'Rechazado'
              return (
                <div key={d.id} style={{background:'#fff',borderRadius:12,border:'1px solid #E7E7E3',marginBottom:12,overflow:'hidden',boxShadow:'0 1px 4px rgba(0,0,0,.06)'}}>
                  <div style={{padding:'14px 18px',borderBottom:'1px solid #F0F0EC',display:'flex',alignItems:'center',gap:12}}>
                    <span style={{background:stBg,color:stColor,border:'1px solid '+stColor,borderRadius:6,padding:'2px 9px',fontSize:12,fontWeight:700}}>{stLabel}</span>
                    <span style={{fontSize:12.5,color:'#8a8a82',fontFamily:'IBM Plex Mono,monospace'}}>{d.fecha}</span>
                    {d.confirmedAt && <span style={{fontSize:11.5,color:'#8a8a82',flex:1,textAlign:'right'}}>Confirmado: {d.confirmedAt}</span>}
                  </div>
                  {st === 'rechazado' && d.motivoRechazo && (
                    <div style={{padding:'8px 18px',background:'#FBEAE8',borderBottom:'1px solid #f5c6c3',fontSize:12.5,color:'#C2473D'}}>
                      <b>Motivo:</b> {d.motivoRechazo}
                    </div>
                  )}
                  <div style={{padding:'14px 18px'}}>
                    {d.lines.map((l,i) => (
                      <div key={i} style={{display:'flex',alignItems:'center',gap:10,padding:'5px 0',borderBottom:i<d.lines.length-1?'1px solid #F5F5F0':'none'}}>
                        <span style={{flex:1,fontWeight:600,fontSize:13.5}}>{rCodeName[l.code]||l.code}</span>
                        <span style={{fontSize:12.5,color:'#6a6a62'}}>Talle {l.talle}</span>
                        <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13.5}}>×{l.qty}</span>
                      </div>
                    ))}
                  </div>
                </div>
              )
            })}
          </div>
        </div>
        )}

        {receptorTab === 'extras' && isReceptorReposiciones && (
          <div style={{display:'flex',flexDirection:'column',gap:12}}>
            <div style={{display:'flex',justifyContent:'flex-end'}}>
              <button className="btn btn-dark" onClick={()=>{setDescExtraForm({jugadorNombre:'',jugadorNumero:'',jugadorLibre:false,fecha:'',prendas:[{articulo:'',precio:0,cantidad:1,estampado:0}]});setDescExtraModal(true)}}>+ Descuento</button>
            </div>
            {(db.descExtras||[]).length === 0
              ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>Sin descuentos adicionales registrados.</div>
              : (() => {
                  const _sorted = [...(db.descExtras||[])].sort((a,b)=>{const[da,ma,ya]=a.fecha.split('/');const[db2,mb,yb]=b.fecha.split('/');return(yb-ya)||((mb-ma)||(db2-da))})
                  const _gMap = {}; const _gOrder = []
                  _sorted.forEach(e=>{ const k=e.jugadorNombre+'|'+e.fecha; if(!_gMap[k]){_gMap[k]={k,fecha:e.fecha,jugadorNombre:e.jugadorNombre,jugadorNumero:e.jugadorNumero,items:[]};_gOrder.push(k)} _gMap[k].items.push(e) })
                  return (
                    <div className="card" style={{padding:0,overflow:'hidden'}}>
                      <div style={{overflowX:'auto'}}>
                        <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                          <thead>
                            <tr style={{background:'#2a2a2a',color:'#f2cb12'}}>
                              <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>FECHA</th>
                              <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>JUGADOR</th>
                              <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>PRENDAS</th>
                              <th style={{padding:'7px 12px',textAlign:'right',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>TOTAL</th>
                              <th style={{padding:'7px 12px'}}></th>
                            </tr>
                          </thead>
                          <tbody>
                            {_gOrder.map((k,gi)=>{
                              const g=_gMap[k]
                              const total=g.items.reduce((s,e)=>s+e.precio*(e.cantidad||1),0)
                              const resumen=g.items.map(e=>`${e.articulo}${(e.cantidad||1)>1?' ×'+(e.cantidad||1):''}`).join(', ')
                              return (
                                <tr key={k} onClick={()=>setDescExtraDetail(g)} style={{borderBottom:'1px solid #F0F0EC',background:gi%2===0?'#fff':'#FAFAF8',cursor:'pointer'}}>
                                  <td style={{padding:'8px 12px',fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>{g.fecha}</td>
                                  <td style={{padding:'8px 12px',fontWeight:500,whiteSpace:'nowrap'}}>
                                    <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11,color:'#8a8a82',marginRight:6}}>{g.jugadorNumero}</span>{g.jugadorNombre}
                                  </td>
                                  <td style={{padding:'8px 12px',fontSize:12,color:'#5a5a50'}}>{resumen}</td>
                                  <td style={{padding:'8px 12px',textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontWeight:700}}>$ {total.toLocaleString('es-UY')}</td>
                                  <td style={{padding:'8px 10px',textAlign:'right',fontSize:11,color:'#8a8a82'}}>›</td>
                                </tr>
                              )
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )
                })()
            }
          </div>
        )}

        {receptorTab === 'plantel' && (
          <div style={{display:'flex',flexDirection:'column',gap:12}}>
            <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}>
              <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4}}>INDUMENTARIA DE JUEGO</div>
              <div style={{display:'flex',gap:8}}>
                {(db.plantel||[]).length > 0 && <button className="btn" onClick={downloadPlantelExcel} style={{fontSize:12.5}}>⬇ Excel</button>}
                <button className="btn btn-dark" onClick={() => { setPlantelForm({id:null,numero:'',nombre:'',posicion:'Jugador',talleCamiseta:'L',cantCamiseta:1,talleShort:'L',cantShort:1}); setPlantelModalSection(null); setPlantelModal(true) }}>+ Jugador</button>
              </div>
            </div>
            {(db.plantel||[]).length === 0
              ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>No hay jugadores en el plantel.</div>
              : (() => {
                  const jugadoresPlantel = (db.plantel||[]).filter(j => j.nombre.trim().toLowerCase() !== 'libre')
                  const contarTalles = campo => {
                    const counts = {}
                    jugadoresPlantel.forEach(j => { const t = j[campo]; if(t) counts[t] = (counts[t]||0)+1 })
                    return Object.entries(counts).sort((a,b) => TALLE_ORDER.indexOf(a[0]) - TALLE_ORDER.indexOf(b[0]))
                  }
                  const tallesCam = contarTalles('talleCamiseta')
                  const tallesSht = contarTalles('talleShort')
                  const maxCam = Math.max(...tallesCam.map(([,v])=>v), 1)
                  const maxSht = Math.max(...tallesSht.map(([,v])=>v), 1)
                  const BarFila = ({talle, qty, max, campo}) => (
                    <div onClick={() => setTalleDetalle({campo, talle})}
                      style={{display:'flex',alignItems:'center',gap:8,marginBottom:6,cursor:'pointer',borderRadius:6,padding:'2px 0'}}>
                      <div style={{width:28,fontWeight:700,fontSize:13,textAlign:'right',flexShrink:0}}>{talle}</div>
                      <div style={{flex:1,background:'#ECECE8',borderRadius:4,height:22,overflow:'hidden'}}>
                        <div style={{width:`${(qty/max)*100}%`,background:'#f2cb12',height:'100%',borderRadius:4,minWidth:4}}/>
                      </div>
                      <div style={{width:20,fontWeight:700,fontSize:13,flexShrink:0}}>{qty}</div>
                    </div>
                  )
                  const cell = {padding:'13px 20px',borderBottom:'1px solid #F0F0EC',fontSize:13.5,display:'flex',alignItems:'center'}
                  const cellSm = {padding:'10px 16px',borderBottom:'1px solid #F0F0EC',fontSize:13,background:'#fff'}
                  const val = (j, cat, field) => (j[cat]||{})[field] || <span style={{color:'#ccc'}}>—</span>
                  return (<>
                    <div style={{display:'flex',gap:16,alignItems:'flex-start',flexWrap:'wrap'}}>
                      <div className="card" style={{padding:0,overflow:'hidden',flexShrink:0,overflowX:'auto'}}>
                        <div style={{display:'grid',gridTemplateColumns:'50px max-content 80px 90px 90px 60px'}}>
                          {['Nº','NOMBRE','POSICIÓN','CAMISETA','SHORT',''].map((h,i)=>(
                            <div key={i} style={{padding:'11px 20px',background:'#121212',color:'#f2cb12',fontWeight:700,fontSize:11,letterSpacing:'.04em',whiteSpace:'nowrap'}}>{h}</div>
                          ))}
                          {(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).map(j => {
                            const isLibre = j.nombre.trim().toLowerCase()==='libre'
                            const isGolero = j.posicion==='Golero'
                            const baseBg = isLibre?'#3a3a3a':isGolero?'#A5D6A7':'#fff'
                            const textColor = isLibre?'#888':'#1a1a1a'
                            const c = {...cell,background:baseBg,color:textColor}
                            return (
                              <Fragment key={j.id}>
                                <div style={{...c,fontWeight:800,fontSize:15}}>{j.numero||'—'}</div>
                                <div style={{...c,fontWeight:700,fontStyle:isLibre?'italic':undefined,textTransform:isLibre?undefined:'uppercase',whiteSpace:'nowrap'}}>{j.nombre}</div>
                                <div style={{...c,fontSize:12}}>{j.posicion||'Jugador'}</div>
                                <div style={c}>{j.talleCamiseta}{(j.cantCamiseta||1)>1?<span style={{color:'#8a8a82',fontSize:11,marginLeft:4}}>×{j.cantCamiseta}</span>:null}</div>
                                <div style={c}>{j.talleShort}{(j.cantShort||1)>1?<span style={{color:'#8a8a82',fontSize:11,marginLeft:4}}>×{j.cantShort}</span>:null}</div>
                                <div style={{...c,gap:6,justifyContent:'flex-end',cursor:'default'}}>
                                  <button onClick={e=>{e.stopPropagation();setPlantelForm({...j,cantCamiseta:j.cantCamiseta||1,cantShort:j.cantShort||1});setPlantelModalSection('juego');setPlantelModal(true)}} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px'}}>✎</button>
                                  <button onClick={e=>{e.stopPropagation();deletePlantelJugador(j.id)}} style={{background:'none',border:'none',cursor:'pointer',color:'#C2473D',fontSize:16,fontWeight:700,padding:'2px 4px'}}>×</button>
                                </div>
                              </Fragment>
                            )
                          })}
                        </div>
                      </div>
                      <div style={{display:'flex',flexDirection:'column',gap:12,flexShrink:0}}>
                        <div className="card" style={{padding:'16px 20px',minWidth:200}}>
                          <div style={{fontSize:12,fontWeight:700,color:'#121212',letterSpacing:'.04em',marginBottom:12,textAlign:'center'}}>TALLES CAMISETA</div>
                          {tallesCam.map(([t,q]) => <BarFila key={t} talle={t} qty={q} max={maxCam} campo="talleCamiseta"/>)}
                        </div>
                        <div className="card" style={{padding:'16px 20px',minWidth:200}}>
                          <div style={{fontSize:12,fontWeight:700,color:'#121212',letterSpacing:'.04em',marginBottom:12,textAlign:'center'}}>TALLES SHORT</div>
                          {tallesSht.map(([t,q]) => <BarFila key={t} talle={t} qty={q} max={maxSht} campo="talleShort"/>)}
                        </div>
                      </div>
                    </div>
                    {jugadoresPlantel.length > 0 && (() => {
                      const jug = [...jugadoresPlantel].sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
                      const tblH = (cols) => cols.map((h,i)=>(<div key={i} style={{padding:'10px 16px',background:'#121212',color:'#f2cb12',fontWeight:700,fontSize:11,letterSpacing:'.04em',whiteSpace:'nowrap'}}>{h}</div>))
                      return (<>
                        <div style={{marginTop:24}}>
                          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:12}}>
                            <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4}}>INDUMENTARIA ENTRENAMIENTO</div>
                            <button className="btn" onClick={downloadEntrenamientoExcel} style={{fontSize:12.5}}>⬇ Excel</button>
                          </div>
                          <div style={{overflowX:'auto'}}>
                            <div className="card" style={{padding:0,overflow:'hidden',width:'max-content'}}>
                              <div style={{display:'grid',gridTemplateColumns:'50px max-content 85px 85px 105px 85px 95px 110px 85px 48px'}}>
                                {tblH(['Nº','NOMBRE','REMERA','BUZO','CAMP.LLUVIA','SHORT','PANTALÓN','REM.TÉRMICA','CALZA',''])}
                                {jug.map(j=>(
                                  <Fragment key={j.id}>
                                    <div style={{...cellSm,fontWeight:800,fontSize:15}}>{j.numero||'—'}</div>
                                    <div style={{...cellSm,fontWeight:700,textTransform:'uppercase',whiteSpace:'nowrap'}}>{j.nombre}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','remera')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','buzo')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','camperaLluvia')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','short')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','pantalon')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','remeraTermica')}</div>
                                    <div style={cellSm}>{val(j,'tallesEntrenamiento','calza')}</div>
                                    <div style={{...cellSm,justifyContent:'center',display:'flex'}}><button onClick={e=>{e.stopPropagation();setPlantelForm({...j,cantCamiseta:j.cantCamiseta||1,cantShort:j.cantShort||1});setPlantelModalSection('entrenamiento');setPlantelModal(true)}} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px'}}>✎</button></div>
                                  </Fragment>
                                ))}
                              </div>
                            </div>
                          </div>
                        </div>
                        <div style={{marginTop:24,paddingBottom:24}}>
                          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:12}}>
                            <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4}}>INDUMENTARIA CASUAL</div>
                            <button className="btn" onClick={downloadCasualExcel} style={{fontSize:12.5}}>⬇ Excel</button>
                          </div>
                          <div style={{overflowX:'auto'}}>
                            <div className="card" style={{padding:0,overflow:'hidden',width:'max-content'}}>
                              <div style={{display:'grid',gridTemplateColumns:'50px max-content 85px 95px 95px 85px 48px'}}>
                                {tblH(['Nº','NOMBRE','REMERA','CAMPERA','PANTALÓN','SHORT',''])}
                                {jug.map(j=>(
                                  <Fragment key={j.id}>
                                    <div style={{...cellSm,fontWeight:800,fontSize:15}}>{j.numero||'—'}</div>
                                    <div style={{...cellSm,fontWeight:700,textTransform:'uppercase',whiteSpace:'nowrap'}}>{j.nombre}</div>
                                    <div style={cellSm}>{val(j,'tallesCasual','remera')}</div>
                                    <div style={cellSm}>{val(j,'tallesCasual','campera')}</div>
                                    <div style={cellSm}>{val(j,'tallesCasual','pantalon')}</div>
                                    <div style={cellSm}>{val(j,'tallesCasual','short')}</div>
                                    <div style={{...cellSm,justifyContent:'center',display:'flex'}}><button onClick={e=>{e.stopPropagation();setPlantelForm({...j,cantCamiseta:j.cantCamiseta||1,cantShort:j.cantShort||1});setPlantelModalSection('casual');setPlantelModal(true)}} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px'}}>✎</button></div>
                                  </Fragment>
                                ))}
                              </div>
                            </div>
                          </div>
                        </div>
                      </>)
                    })()}
                  </>)
                })()
            }
          </div>
        )}

        {/* Rechazar modal */}
        {rechazarModal.delId !== null && (
          <div className="modal-overlay" onClick={() => setRechazarModal({ delId: null, motivo: '' })}>
            <div className="modal-box" onClick={e => e.stopPropagation()} style={{maxWidth:420}}>
              <div className="modal-header">
                <div className="modal-title">Motivo de rechazo</div>
                <button className="modal-close" onClick={() => setRechazarModal({ delId: null, motivo: '' })}>×</button>
              </div>
              <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
                <p style={{margin:0,fontSize:13.5,color:'#6a6a62'}}>Explicá brevemente por qué rechazás esta entrega.</p>
                <div className="form-group">
                  <label className="field-label">Motivo</label>
                  <textarea
                    className="field-input"
                    rows={3}
                    style={{resize:'vertical',fontFamily:'inherit'}}
                    placeholder="Ej: Talle incorrecto, artículo dañado…"
                    value={rechazarModal.motivo}
                    onChange={e => setRechazarModal(p => ({...p, motivo: e.target.value}))}
                  />
                </div>
                {!rechazarModal.motivo.trim() && (
                  <div style={{fontSize:12,color:'#8a8a82'}}>El motivo es obligatorio para rechazar.</div>
                )}
                <div style={{display:'flex',gap:10}}>
                  <button className="btn btn-ghost" style={{flex:1}} onClick={() => setRechazarModal({ delId: null, motivo: '' })}>Cancelar</button>
                  <button
                    style={{flex:1,padding:'10px 0',borderRadius:8,border:'none',cursor:rechazarModal.motivo.trim()?'pointer':'not-allowed',fontWeight:700,fontSize:14,background:rechazarModal.motivo.trim()?'#C2473D':'#e0a09a',color:'#fff'}}
                    onClick={() => { if(rechazarModal.motivo.trim()) receptorRechazar(rechazarModal.delId, rechazarModal.motivo.trim()) }}
                  >✕ Rechazar entrega</button>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Modal: Nueva/Editar reposición (rol Receptor + Reposiciones) */}
        {repModal && (
          <div className="modal-backdrop" onClick={closeRepModal}>
            <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:600,width:'96%'}}>
              <div className="modal-header">
                <div className="modal-title">{repForm.editId ? 'Editar reposición' : 'Nueva reposición'}</div>
                <button className="modal-close" onClick={closeRepModal}>×</button>
              </div>
              <div className="modal-body" style={{maxHeight:'70vh',overflowY:'auto'}}>
                <div className="form-group">
                  <label className="field-label">Concepto</label>
                  <input className="field-input" value={repForm.concepto} onChange={e => setRepForm(p=>({...p,concepto:e.target.value}))} placeholder="Ej. Reposición vs. Danubio" autoFocus />
                </div>
                {/* Torneo y Fecha */}
                <div style={{display:'flex',gap:12,marginTop:4,alignItems:'flex-end'}}>
                  <div className="form-group" style={{flex:1,marginBottom:0}}>
                    <label className="field-label">Torneo</label>
                    <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
                      {['APERTURA','CLAUSURA','INTERMEDIO','COPA AUF','LIBERTADORES','SUDAMERICANA'].map(t=>(
                        <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,torneo:t,fechaTorneo:(TORNEO_FECHAS[t]||['1'])[0]}))}
                          style={{padding:'6px 10px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                            borderColor:repForm.torneo===t?'#f2cb12':'#ECECE8',
                            background:repForm.torneo===t?'#FFF8D6':'#fff',
                            color:repForm.torneo===t?'#7a5800':'#8a8a82'}}>
                          {t}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="form-group" style={{marginBottom:0}}>
                    <label className="field-label">Fecha</label>
                    <select className="field-input" value={repForm.fechaTorneo} onChange={e=>setRepForm(p=>({...p,fechaTorneo:e.target.value}))}>
                      {(TORNEO_FECHAS[repForm.torneo]||[]).map(f=><option key={f} value={f}>{f}</option>)}
                    </select>
                  </div>
                </div>
                {/* Fecha Partido — siempre visible */}
                <div className="form-group" style={{marginTop:10}}>
                  <label className="field-label">Fecha Partido <span style={{fontWeight:400,color:'#8a8a82'}}>(DD/MM/YYYY — opcional, define el mes para descuentos)</span></label>
                  <input className="field-input" value={repForm.fechaPartido||''} onChange={e=>setRepForm(p=>({...p,fechaPartido:e.target.value}))} placeholder="Ej. 31/07/2025" style={{maxWidth:160}} />
                </div>
                {/* Selector de tipo de camiseta — uno por posición */}
                <div style={{display:'flex',gap:16,marginTop:14}}>
                  <div style={{flex:1}}>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',marginBottom:6}}>EQUIPO JUGADORES</div>
                    <div style={{display:'flex',gap:6}}>
                      {REP_TIPOS_JUGADOR.map(t=>(
                        <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,tipoCamisetaJugador:t}))}
                          style={{flex:1,padding:'6px 4px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                            borderColor:repForm.tipoCamisetaJugador===t?'#f2cb12':'#ECECE8',
                            background:repForm.tipoCamisetaJugador===t?'#FFF8D6':'#fff',
                            color:repForm.tipoCamisetaJugador===t?'#7a5800':'#8a8a82'}}>
                          {t}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div style={{flex:1}}>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',marginBottom:6}}>EQUIPO GOLEROS</div>
                    <div style={{display:'flex',gap:6}}>
                      {REP_TIPOS_GOLERO.map(t=>(
                        <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,tipoCamisetaGolero:t}))}
                          style={{flex:1,padding:'6px 4px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                            borderColor:repForm.tipoCamisetaGolero===t?'#f2cb12':'#ECECE8',
                            background:repForm.tipoCamisetaGolero===t?'#FFF8D6':'#fff',
                            color:repForm.tipoCamisetaGolero===t?'#7a5800':'#8a8a82'}}>
                          {t}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>

                <div style={{marginTop:16}}>
                  <div style={{display:'flex',alignItems:'center',justifyContent:'flex-end',gap:6,marginBottom:4}}>
                    <span style={{fontSize:11,fontWeight:700,color:'#5a5a50'}}>Descuentos:</span>
                    <button type="button" onClick={()=>setTodosDescuentos(null)} style={{padding:'3px 12px',borderRadius:5,border:'2px solid #2d6a4f',background:'#d8f3dc',color:'#1b4332',fontWeight:700,fontSize:11,cursor:'pointer'}}>SÍ</button>
                    <button type="button" onClick={()=>setTodosDescuentos(0)} style={{padding:'3px 12px',borderRadius:5,border:'2px solid #ccc',background:'#f5f5f5',color:'#999',fontWeight:700,fontSize:11,cursor:'pointer'}}>NO</button>
                  </div>
                  <div style={{display:'grid',gridTemplateColumns:'40px 1fr 62px 38px 62px 38px',gap:4,marginBottom:4,fontSize:10,fontWeight:700,color:'#8a8a82',padding:'4px 6px',background:'#F5F5F0',borderRadius:6}}>
                    <div>Nº</div><div>NOMBRE</div><div style={{textAlign:'center'}}>CAM.</div><div style={{textAlign:'center'}}>DC</div><div style={{textAlign:'center'}}>SHT.</div><div style={{textAlign:'center'}}>DS</div>
                  </div>
                  {repForm.rows.map((r, i) => {
                    const hasQty = Number(r.cantCamiseta)>0 || Number(r.cantShort)>0
                    const isLibre = r.nombre.trim().toLowerCase()==='libre'
                    return (
                      <div key={i} style={{display:'grid',gridTemplateColumns:'40px 1fr 62px 38px 62px 38px',gap:4,marginBottom:3,alignItems:'center',padding:'5px 6px',borderRadius:6,
                        background:isLibre?'#3a3a3a':hasQty?'#FFFDF0':'transparent',border:hasQty?'1px solid #f2cb12':'1px solid transparent'}}>
                        <div style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,color:isLibre?'#888':undefined}}>{r.numero||'—'}</div>
                        <div>
                          <span style={{fontWeight:600,fontSize:13,color:isLibre?'#888':undefined,fontStyle:isLibre?'italic':undefined}}>{r.nombre}</span>
                          {!isLibre && <span style={{fontSize:10,color:'#aaa',marginLeft:6}}>{r.posicion||'Jugador'}</span>}
                        </div>
                        <input className="field-input mono" type="number" min="0" value={r.cantCamiseta}
                          onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,cantCamiseta:e.target.value}:x)}))}
                          placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                        {!isLibre
                          ? <input className="field-input mono" type="number" min="0"
                              value={r.descuentoCamiseta===null||r.descuentoCamiseta===undefined?'':r.descuentoCamiseta}
                              onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,descuentoCamiseta:e.target.value===''?null:Number(e.target.value)}:x)}))}
                              placeholder={r.cantCamiseta||'—'} title="Cantidad con descuento (vacío = todas)"
                              style={{textAlign:'center',padding:'5px 2px'}} />
                          : <div/>}
                        <input className="field-input mono" type="number" min="0" value={r.cantShort}
                          onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,cantShort:e.target.value}:x)}))}
                          placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                        {!isLibre
                          ? <input className="field-input mono" type="number" min="0"
                              value={r.descuentoShort===null||r.descuentoShort===undefined?'':r.descuentoShort}
                              onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,descuentoShort:e.target.value===''?null:Number(e.target.value)}:x)}))}
                              placeholder={r.cantShort||'—'} title="Cantidad con descuento (vacío = todas)"
                              style={{textAlign:'center',padding:'5px 2px'}} />
                          : <div/>}
                      </div>
                    )
                  })}
                </div>
                {/* Camisetas adicionales (juveniles / números no fijos) */}
                <div style={{marginTop:16,borderTop:'1px dashed #E0E0D8',paddingTop:12}}>
                  <div style={{fontSize:10,fontWeight:700,color:'#8a8a82',letterSpacing:'.05em',marginBottom:8}}>CAMISETAS ADICIONALES</div>
                  {(repForm.extraRows||[]).map((r,i) => {
                    const hasQty = Number(r.cantCamiseta)>0 || Number(r.cantShort)>0
                    const upd = (field,val) => setRepForm(p=>({...p,extraRows:p.extraRows.map((x,ix)=>ix===i?{...x,[field]:val}:x)}))
                    const rem = () => setRepForm(p=>({...p,extraRows:p.extraRows.filter((_,ix)=>ix!==i)}))
                    return (
                      <div key={i} style={{display:'grid',gridTemplateColumns:'46px 1fr 54px 52px 36px 54px 52px 36px 24px',gap:4,marginBottom:4,alignItems:'center',padding:'5px 6px',borderRadius:6,
                        background:hasQty?'#FFFDF0':'#F9F9F6',border:hasQty?'1px solid #f2cb12':'1px solid #E8E8E0'}}>
                        <input className="field-input mono" value={r.numero} onChange={e=>upd('numero',e.target.value)}
                          placeholder="Nº" style={{textAlign:'center',padding:'5px 2px',fontWeight:700}} />
                        <input className="field-input" value={r.nombre} onChange={e=>upd('nombre',e.target.value)}
                          placeholder="Nombre (opcional)" style={{padding:'5px 6px',fontSize:12}} />
                        <select className="field-input" value={r.talleCamiseta} onChange={e=>upd('talleCamiseta',e.target.value)} style={{padding:'5px 2px',fontSize:11}}>
                          {[...TALLES_ADULTO,...TALLES_NINO].map(t=><option key={t} value={t}>{t}</option>)}
                        </select>
                        <input className="field-input mono" type="number" min="0" value={r.cantCamiseta} onChange={e=>upd('cantCamiseta',e.target.value)}
                          placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                        <input className="field-input mono" type="number" min="0"
                          value={r.descuentoCamiseta===null||r.descuentoCamiseta===undefined?'':r.descuentoCamiseta}
                          onChange={e=>upd('descuentoCamiseta',e.target.value===''?null:Number(e.target.value))}
                          placeholder={r.cantCamiseta||'—'} title="Cantidad con descuento (vacío = todas)"
                          style={{textAlign:'center',padding:'5px 2px'}} />
                        <select className="field-input" value={r.talleShort} onChange={e=>upd('talleShort',e.target.value)} style={{padding:'5px 2px',fontSize:11}}>
                          {[...TALLES_ADULTO,...TALLES_NINO].map(t=><option key={t} value={t}>{t}</option>)}
                        </select>
                        <input className="field-input mono" type="number" min="0" value={r.cantShort} onChange={e=>upd('cantShort',e.target.value)}
                          placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                        <input className="field-input mono" type="number" min="0"
                          value={r.descuentoShort===null||r.descuentoShort===undefined?'':r.descuentoShort}
                          onChange={e=>upd('descuentoShort',e.target.value===''?null:Number(e.target.value))}
                          placeholder={r.cantShort||'—'} title="Cantidad con descuento (vacío = todas)"
                          style={{textAlign:'center',padding:'5px 2px'}} />
                        <button type="button" onClick={rem} style={{padding:'4px',border:'none',background:'none',cursor:'pointer',color:'#C00',fontSize:18,lineHeight:1,textAlign:'center'}}>×</button>
                      </div>
                    )
                  })}
                  <button type="button"
                    onClick={()=>setRepForm(p=>({...p,extraRows:[...(p.extraRows||[]),{numero:'',nombre:'',talleCamiseta:'L',talleShort:'L',cantCamiseta:'',cantShort:'',descuentoCamiseta:null,descuentoShort:null}]}))}
                    style={{marginTop:4,padding:'7px 14px',borderRadius:6,border:'1px dashed #C0C0B8',background:'transparent',color:'#666',fontSize:12,cursor:'pointer',fontWeight:600}}>
                    + Agregar camiseta
                  </button>
                </div>
                {/* Observaciones */}
                <div style={{marginTop:16,borderTop:'1px dashed #E0E0D8',paddingTop:12}}>
                  <label className="field-label">Observaciones <span style={{fontWeight:400,color:'#8a8a82'}}>(opcional)</span></label>
                  <textarea className="field-input" rows={3} value={repForm.observaciones||''}
                    onChange={e=>setRepForm(p=>({...p,observaciones:e.target.value}))}
                    placeholder="Notas internas sobre esta reposición..."
                    style={{resize:'vertical',fontFamily:'inherit',fontSize:13,lineHeight:1.5}} />
                </div>
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={closeRepModal} disabled={repSaving}>Cancelar</button>
                <button className="btn btn-dark" onClick={saveReposicion} disabled={repSaving}>{repSaving ? 'Guardando…' : (repForm.editId ? 'Guardar cambios' : 'Guardar reposición')}</button>
              </div>
            </div>
          </div>
        )}

        {/* Modal: Detalle Descuento Extra */}
        {descExtraDetail && (
          <div className="modal-backdrop" onClick={() => setDescExtraDetail(null)}>
            <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:480,width:'96%'}}>
              <div className="modal-header">
                <div>
                  <div style={{fontWeight:700,fontSize:16}}>
                    <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:13,color:'#8a8a82',marginRight:8}}>{descExtraDetail.jugadorNumero}</span>
                    {descExtraDetail.jugadorNombre}
                  </div>
                  <div style={{fontSize:12,color:'#8a8a82',marginTop:2}}>{descExtraDetail.fecha}</div>
                </div>
                <button className="modal-close" onClick={() => setDescExtraDetail(null)}>×</button>
              </div>
              <div className="modal-body" style={{maxHeight:'60vh',overflowY:'auto',padding:'12px 16px'}}>
                <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                  <thead>
                    <tr style={{color:'#8a8a82',fontSize:11,textTransform:'uppercase',borderBottom:'1px solid #E0E0D8'}}>
                      <th style={{padding:'4px 8px 8px',textAlign:'left',fontWeight:600}}>Prenda</th>
                      <th style={{padding:'4px 8px 8px',textAlign:'center',fontWeight:600}}>Cant.</th>
                      <th style={{padding:'4px 8px 8px',textAlign:'right',fontWeight:600}}>Total</th>
                      <th style={{padding:'4px 4px 8px'}}></th>
                    </tr>
                  </thead>
                  <tbody>
                    {descExtraDetail.items.map(e => (
                      <tr key={e.id} style={{borderBottom:'1px solid #F0F0EC'}}>
                        <td style={{padding:'9px 8px'}}>
                          <div style={{fontWeight:500}}>{e.articulo}</div>
                          {e.observaciones && <div style={{fontSize:11,color:'#8a8a82',fontStyle:'italic',marginTop:2}}>{e.observaciones}</div>}
                        </td>
                        <td style={{padding:'9px 8px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace'}}>{e.cantidad||1}</td>
                        {!hideMoney && <td style={{padding:'9px 8px',textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontWeight:700}}>$ {(e.precio*(e.cantidad||1)).toLocaleString('es-UY')}</td>}
                        <td style={{padding:'9px 4px',textAlign:'right',whiteSpace:'nowrap'}}>
                          <button onClick={() => { setDescExtraForm({...e,observaciones:e.observaciones||''}); setDescExtraModal(true) }} title="Editar" style={{background:'none',border:'none',cursor:'pointer',color:'#5a5a50',fontSize:14,padding:'2px 5px'}}>✎</button>
                          <button onClick={() => { deleteDescExtra(e.id); setDescExtraDetail(p => p.items.length===1 ? null : {...p, items: p.items.filter(x=>x.id!==e.id)}) }} title="Eliminar" style={{background:'none',border:'none',cursor:'pointer',color:'#c0392b',fontSize:16,padding:'2px 5px',lineHeight:1}}>×</button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',fontSize:14,padding:'10px 8px 0',borderTop:'2px solid #E0E0D8',marginTop:4}}>
                  Total: $ {descExtraDetail.items.reduce((s,e)=>s+e.precio*(e.cantidad||1),0).toLocaleString('es-UY')}
                </div>
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => setDescExtraDetail(null)}>Cerrar</button>
              </div>
            </div>
          </div>
        )}

        {/* Modal: Detalle Reposición (rol Receptor + Reposiciones) */}
        {repDetail && (
          <div className="modal-backdrop" onClick={() => setRepDetail(null)}>
            <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:580,width:'96%'}}>
              <div className="modal-header">
                <div style={{flex:1,minWidth:0}}>
                  {repConceptoEdit !== null ? (
                    <div style={{display:'flex',gap:6,alignItems:'center'}}>
                      <input className="field-input" value={repConceptoEdit} onChange={e=>setRepConceptoEdit(e.target.value)}
                        onKeyDown={e=>{if(e.key==='Enter')saveRepConcepto();if(e.key==='Escape')setRepConceptoEdit(null)}}
                        autoFocus style={{fontWeight:700,fontSize:16,flex:1}} />
                      <button className="btn btn-dark" style={{padding:'6px 12px',fontSize:13}} onClick={saveRepConcepto}>✓</button>
                      <button className="btn btn-ghost" style={{padding:'6px 10px',fontSize:13}} onClick={()=>setRepConceptoEdit(null)}>✕</button>
                    </div>
                  ) : (
                    <div style={{display:'flex',alignItems:'center',gap:8}}>
                      <div className="modal-title">{repDetail.concepto}</div>
                      <button onClick={()=>setRepConceptoEdit(repDetail.concepto)} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px',lineHeight:1}}>✎</button>
                    </div>
                  )}
                  <div style={{fontSize:12.5,color:'#8a8a82',marginTop:2}}>
                    {repDetail.fecha}
                    {repDetail.torneo && <span style={{marginLeft:8,fontWeight:700,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:4,padding:'1px 7px',fontSize:11}}>
                      {(()=>{const _f=repDetail.fechaTorneo;const _fin=_f&&(_f==='Final'||_f==='NaN'||Number.isNaN(_f));return _fin?'Final '+repDetail.torneo:repDetail.torneo+(_f?' · Fecha '+_f:'')})()}
                    </span>}
                  </div>
                  {repDetail.creadoPor && <div style={{fontSize:11.5,color:'#8a8a82',marginTop:2}}>Creado por: {repDetail.creadoPor}</div>}
                </div>
                <button className="modal-close" onClick={() => { setRepConceptoEdit(null); setRepDetail(null) }}>×</button>
              </div>
              <div className="modal-body" style={{maxHeight:'60vh',overflowY:'auto'}}>
                {/* Tipos de camiseta usados en esta reposición */}
                {(repDetail.tipoCamisetaJugador||repDetail.tipoCamisetaGolero) && (
                  <div style={{display:'flex',gap:8,marginBottom:12,flexWrap:'wrap'}}>
                    {repDetail.tipoCamisetaJugador && (
                      <span style={{fontSize:12,fontWeight:700,background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:5,padding:'3px 10px'}}>
                        Jugadores: {repDetail.tipoCamisetaJugador}
                      </span>
                    )}
                    {repDetail.tipoCamisetaGolero && (
                      <span style={{fontSize:12,fontWeight:700,background:'#F0F0EC',border:'1px solid #ccc',borderRadius:5,padding:'3px 10px'}}>
                        Goleros: {repDetail.tipoCamisetaGolero}
                      </span>
                    )}
                  </div>
                )}
                <div style={{display:'grid',gridTemplateColumns:'40px 1fr 80px 80px',gap:6,marginBottom:4,fontSize:10,fontWeight:700,color:'#8a8a82',background:'#F5F5F0',borderRadius:6,padding:'5px 6px'}}>
                  <div>Nº</div><div>NOMBRE</div><div style={{textAlign:'center'}}>CAMISETA</div><div style={{textAlign:'center'}}>SHORT</div>
                </div>
                {(repDetail.jugadores||[]).map((j,i) => {
                  const goleroRowBg = j.posicion==='Golero'
                    ? j.tipoCamiseta==='NEGRO'   ? {background:'#d0d0d0',borderBottom:'1px solid #bbb'}
                    : j.tipoCamiseta==='NARANJA'  ? {background:'#FFE5CC',borderBottom:'1px solid #FFB870'}
                    : j.tipoCamiseta==='CREMA'    ? {background:'#FFF8E8',borderBottom:'1px solid #EDE0C0'}
                    : {borderBottom:'1px solid #F5F5F0'}
                    : {borderBottom:'1px solid #F5F5F0'}
                  return (
                    <div key={i} style={{display:'grid',gridTemplateColumns:'40px 1fr 80px 80px',gap:6,padding:'6px 6px',fontSize:13,alignItems:'center',...goleroRowBg}}>
                      <div style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#6a6a62'}}>{j.numero||'—'}</div>
                      <div>
                        <div style={{fontWeight:500}}>{j.nombre||'—'}</div>
                        {j.talleCamiseta && <div style={{fontSize:10,color:'#8a8a82',marginTop:1}}>CAM {j.talleCamiseta} · SHORT {j.talleShort}</div>}
                      </div>
                      <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:j.cantCamiseta>0?'#1a1a1a':'#ccc'}}>
                        {j.cantCamiseta>0?j.cantCamiseta:'—'}
                      </div>
                      <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:j.cantShort>0?'#1a1a1a':'#ccc'}}>
                        {j.cantShort>0?j.cantShort:'—'}
                      </div>
                    </div>
                  )
                })}
                {(() => {
                  const totCam = (repDetail.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
                  const totSht = (repDetail.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
                  return <div style={{marginTop:10,fontSize:12,color:'#8a8a82',textAlign:'right'}}>
                    {totCam > 0 && <span>{totCam} camiseta{totCam!==1?'s':''}</span>}
                    {totCam > 0 && totSht > 0 && <span style={{margin:'0 6px'}}>·</span>}
                    {totSht > 0 && <span>{totSht} short{totSht!==1?'s':''}</span>}
                  </div>
                })()}
                {/* Observaciones */}
                <div style={{marginTop:14,borderTop:'1px solid #F0F0EC',paddingTop:12}}>
                  <div style={{display:'flex',alignItems:'center',gap:8,marginBottom:6}}>
                    <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em'}}>OBSERVACIONES</span>
                    {repObsEdit === null && <button onClick={()=>setRepObsEdit(repDetail.observaciones||'')} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:13,padding:'1px 4px',lineHeight:1}}>✎</button>}
                  </div>
                  {repObsEdit !== null ? (
                    <div style={{display:'flex',flexDirection:'column',gap:6}}>
                      <textarea className="field-input" rows={3} value={repObsEdit} autoFocus
                        onChange={e=>setRepObsEdit(e.target.value)}
                        onKeyDown={e=>{if(e.key==='Escape')setRepObsEdit(null)}}
                        style={{resize:'vertical',fontFamily:'inherit',fontSize:13,lineHeight:1.5}} />
                      <div style={{display:'flex',gap:6}}>
                        <button className="btn btn-dark" style={{padding:'5px 12px',fontSize:12}} onClick={saveRepObs}>Guardar</button>
                        <button className="btn btn-ghost" style={{padding:'5px 10px',fontSize:12}} onClick={()=>setRepObsEdit(null)}>Cancelar</button>
                      </div>
                    </div>
                  ) : (
                    <div style={{fontSize:13,color:repDetail.observaciones?'#1a1a1a':'#aaa',fontStyle:repDetail.observaciones?'normal':'italic',lineHeight:1.5,cursor:'pointer',minHeight:28}}
                      onClick={()=>setRepObsEdit(repDetail.observaciones||'')}>
                      {repDetail.observaciones || 'Sin observaciones — hacer clic para agregar'}
                    </div>
                  )}
                </div>
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => { setRepObsEdit(null); setRepDetail(null) }}>Cerrar</button>
                <button className="btn btn-ghost" style={{border:'1px solid #2d6a4f',color:'#2d6a4f'}} onClick={() => exportRepToExcel(repDetail)}>↓ Excel</button>
                <button className="btn btn-dark" onClick={() => openRepEdit(repDetail)}>Editar</button>
                <button style={{padding:'8px 16px',borderRadius:7,border:'1px solid #C2473D',background:'#FBEAE8',color:'#C2473D',fontWeight:700,cursor:'pointer'}}
                  onClick={() => { if(window.confirm('¿Eliminar esta reposición?')) deleteReposicion(repDetail.id) }}>Eliminar</button>
              </div>
            </div>
          </div>
        )}

        {/* Modal: Desglose camisetas/shorts enviados por tipo (receptor) */}
        {repDesglose && (() => {
          const esCam = repDesglose === 'camisetas'
          const titulo = esCam ? 'Camisetas enviadas por tipo' : 'Shorts enviados por tipo'
          const desglose = {}
          ;(db.reposiciones||[]).forEach(r => {
            ;(r.jugadores||[]).forEach(j => {
              const tipo = j.tipoCamiseta || '(sin tipo)'
              const qty = esCam ? (Number(j.cantCamiseta)||0) : (Number(j.cantShort)||0)
              if (qty > 0) desglose[tipo] = (desglose[tipo]||0) + qty
            })
          })
          const filas = Object.entries(desglose).sort((a,b)=>b[1]-a[1])
          const totalGeneral = filas.reduce((s,[,v])=>s+v,0)
          const jugTipos = [...REP_TIPOS_JUGADOR]
          const golTipos = [...REP_TIPOS_GOLERO]
          const filasJug = filas.filter(([t])=>jugTipos.includes(t))
          const filasGol = filas.filter(([t])=>golTipos.includes(t))
          const filasOtros = filas.filter(([t])=>!jugTipos.includes(t)&&!golTipos.includes(t))
          const TIPO_COLORS = {
            'TRADICIONAL': {bg:'repeating-linear-gradient(45deg,#f2cb12,#f2cb12 28px,#121212 28px,#121212 56px)', color:'#fff', badge:true},
            'AMARILLA':    {bg:'#f2cb12', color:'#121212'},
            'VERDE':       {bg:'#2d6a4f', color:'#fff'},
            'NEGRO':       {bg:'#2a2a2a', color:'#fff'},
            'NARANJA':     {bg:'#EA580C', color:'#121212'},
            'CREMA':       {bg:'#F5ECD7', color:'#121212'},
          }
          const renderFila = ([tipo, qty]) => {
            const c = TIPO_COLORS[tipo] || {bg:'#F5F5F0', color:'#121212'}
            return (
              <div key={tipo} style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'10px 16px',borderRadius:8,marginBottom:6,background:c.bg}}>
                {c.badge
                  ? <span style={{fontWeight:700,fontSize:13,color:'#fff',background:'#121212',padding:'3px 10px',borderRadius:20}}>{tipo}</span>
                  : <span style={{fontWeight:700,fontSize:14,color:c.color}}>{tipo}</span>
                }
                {c.badge
                  ? <span style={{fontFamily:'Oswald,sans-serif',fontSize:22,color:'#121212',background:'#f2cb12',padding:'2px 14px',borderRadius:20}}>{qty}</span>
                  : <span style={{fontFamily:'Oswald,sans-serif',fontSize:22,color:c.color}}>{qty}</span>
                }
              </div>
            )
          }
          return (
            <div className="modal-backdrop" onClick={()=>setRepDesglose(null)}>
              <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:400,width:'96%'}}>
                <div className="modal-header">
                  <div className="modal-title">{titulo}</div>
                  <button className="modal-close" onClick={()=>setRepDesglose(null)}>×</button>
                </div>
                <div className="modal-body">
                  {filasJug.length > 0 && <>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginBottom:4}}>JUGADORES</div>
                    {filasJug.map(renderFila)}
                  </>}
                  {filasGol.length > 0 && <>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginTop:16,marginBottom:4}}>GOLEROS</div>
                    {filasGol.map(renderFila)}
                  </>}
                  {filasOtros.length > 0 && <>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginTop:16,marginBottom:4}}>OTROS</div>
                    {filasOtros.map(renderFila)}
                  </>}
                  {filas.length === 0 && <div style={{textAlign:'center',color:'#8a8a82',padding:'24px 0'}}>Sin datos.</div>}
                  <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginTop:16,paddingTop:12,borderTop:'2px solid #121212'}}>
                    <span style={{fontWeight:700,fontSize:13}}>TOTAL</span>
                    <span style={{fontFamily:'Oswald,sans-serif',fontSize:26}}>{totalGeneral}</span>
                  </div>
                </div>
                <div className="modal-footer">
                  <button className="btn btn-ghost" onClick={()=>setRepDesglose(null)}>Cerrar</button>
                </div>
              </div>
            </div>
          )
        })()}

        {/* Modal: Descuento adicional (receptor) */}
        {descExtraModal && (
          <div className="modal-backdrop" onClick={()=>setDescExtraModal(false)}>
            <div className="modal modal-sm" onClick={e=>e.stopPropagation()}>
              <div className="modal-header">
                <div className="modal-title">{descExtraForm.id?'Editar descuento':'Descuento adicional'}</div>
                <button className="modal-close" onClick={()=>setDescExtraModal(false)}>×</button>
              </div>
              <div className="modal-body">
                <div className="form-group">
                  <label className="field-label">Fecha</label>
                  <input className="field-input" type="text" placeholder={today()} value={descExtraForm.fecha} onChange={e=>setDescExtraForm(p=>({...p,fecha:e.target.value}))} />
                </div>
                <div className="form-group">
                  <label className="field-label">Del plantel</label>
                  <select className="field-input" value={descExtraForm.jugadorLibre?'':descExtraForm.jugadorNombre}
                    disabled={!!descExtraForm.jugadorLibre}
                    style={descExtraForm.jugadorLibre?{background:'#F5F5F0',color:'#b0b0a8',cursor:'not-allowed'}:{}}
                    onChange={e=>{const j=(db.plantel||[]).find(p=>p.nombre===e.target.value);setDescExtraForm(p=>({...p,jugadorNombre:e.target.value,jugadorNumero:j?.numero||'',jugadorLibre:false}))}}>
                    <option value="">Seleccionar jugador…</option>
                    {(db.plantel||[]).filter(j=>j.nombre?.trim().toLowerCase()!=='libre').sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).map(j=>(<option key={j.id} value={j.nombre}>{j.numero} — {j.nombre}</option>))}
                  </select>
                </div>
                <div style={{textAlign:'center',fontSize:11,color:'#b0b0a8',margin:'-4px 0 4px',letterSpacing:'.04em'}}>— O —</div>
                <div className="form-group">
                  <label className="field-label">Nombre libre</label>
                  <input className="field-input" type="text" placeholder="Nombre de la persona…"
                    value={descExtraForm.jugadorLibre||''}
                    disabled={!!(descExtraForm.jugadorNombre&&!descExtraForm.jugadorLibre)}
                    style={(descExtraForm.jugadorNombre&&!descExtraForm.jugadorLibre)?{background:'#F5F5F0',color:'#b0b0a8',cursor:'not-allowed'}:{}}
                    onChange={e=>setDescExtraForm(p=>({...p,jugadorLibre:e.target.value,jugadorNombre:e.target.value,jugadorNumero:''}))} />
                </div>
                {descExtraForm.id ? (<>
                  <div className="form-group">
                    <label className="field-label">Prenda</label>
                    <select className="field-input" value={descExtraForm.articulo} onChange={e=>{const p=EXTRAS_PRENDAS.find(p=>p.nombre===e.target.value);setDescExtraForm(f=>({...f,articulo:e.target.value,precio:p?.precio||0}))}}>
                      <option value="">Seleccionar prenda…</option>
                      {EXTRAS_PRENDAS.map(p=>(<option key={p.nombre} value={p.nombre}>{p.nombre}</option>))}
                    </select>
                  </div>
                  <div style={{display:'flex',gap:12}}>
                    <div className="form-group" style={{flex:1}}>
                      <label className="field-label">Precio unitario</label>
                      <input className="field-input mono" type="number" value={descExtraForm.precio} readOnly style={{background:'#F5F5F0',color:'#5a5a52'}} />
                    </div>
                    <div className="form-group" style={{width:80}}>
                      <label className="field-label">Cant.</label>
                      <input className="field-input mono" type="number" min="1" value={descExtraForm.cantidad} onChange={e=>setDescExtraForm(p=>({...p,cantidad:Math.max(1,parseInt(e.target.value)||1)}))} style={{textAlign:'center'}} />
                    </div>
                  </div>
                  <div className="form-group" style={{marginTop:4}}>
                    <label className="field-label">Estampados ($)</label>
                    <input className="field-input mono" type="number" min="0" placeholder="0" value={descExtraForm.estampado||''} onChange={e=>setDescExtraForm(p=>({...p,estampado:parseFloat(e.target.value)||0}))} />
                  </div>
                  {descExtraForm.precio>0 && (
                    <div style={{textAlign:'right',fontWeight:700,fontSize:14,fontFamily:'IBM Plex Mono,monospace',color:'#121212'}}>
                      Total: $ {(descExtraForm.precio*(descExtraForm.cantidad||1)+(descExtraForm.estampado||0)).toLocaleString('es-UY')}
                    </div>
                  )}
                </>) : (<>
                  <div style={{borderTop:'1px solid #ECECE8',marginTop:4,paddingTop:12}}>
                    <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>PRENDAS</div>
                    {(descExtraForm.prendas||[]).map((pr,i)=>(
                      <div key={i} style={{marginBottom:8}}>
                        <div style={{display:'flex',gap:8,alignItems:'center'}}>
                          <select style={{flex:1,padding:'6px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                            value={pr.articulo}
                            onChange={e=>{const found=EXTRAS_PRENDAS.find(p=>p.nombre===e.target.value);setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,articulo:e.target.value,precio:found?.precio||0}:p)}))}}>
                            <option value="">Seleccionar prenda…</option>
                            {EXTRAS_PRENDAS.map(p=>(<option key={p.nombre} value={p.nombre}>{p.nombre}</option>))}
                          </select>
                          <input style={{width:52,padding:'6px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,textAlign:'center'}}
                            type="number" min="1" value={pr.cantidad}
                            onChange={e=>setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,cantidad:Math.max(1,parseInt(e.target.value)||1)}:p)}))} />
                          {(descExtraForm.prendas||[]).length>1 && (
                            <button onClick={()=>setDescExtraForm(f=>({...f,prendas:f.prendas.filter((_,j)=>j!==i)}))}
                              style={{background:'none',border:'none',cursor:'pointer',color:'#c0392b',fontSize:18,lineHeight:1,padding:'0 4px',flexShrink:0}}>×</button>
                          )}
                        </div>
                        <div style={{display:'flex',alignItems:'center',gap:6,marginTop:4}}>
                          <span style={{fontSize:11,color:'#8a8a82',whiteSpace:'nowrap'}}>Estampados $</span>
                          <input style={{width:90,padding:'4px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,fontFamily:'IBM Plex Mono,monospace'}}
                            type="number" min="0" placeholder="0" value={pr.estampado||''}
                            onChange={e=>setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,estampado:parseFloat(e.target.value)||0}:p)}))} />
                        </div>
                      </div>
                    ))}
                    <button onClick={()=>setDescExtraForm(f=>({...f,prendas:[...(f.prendas||[]),{articulo:'',precio:0,cantidad:1,estampado:0}]}))}
                      style={{fontSize:12,color:'#5a5a52',background:'none',border:'1px dashed #ccc',borderRadius:6,padding:'5px 12px',cursor:'pointer',width:'100%',marginTop:2}}>
                      + Agregar prenda
                    </button>
                  </div>
                  {(descExtraForm.prendas||[]).some(p=>p.precio>0) && (
                    <div style={{textAlign:'right',fontWeight:700,fontSize:14,fontFamily:'IBM Plex Mono,monospace',color:'#121212',marginTop:10}}>
                      Total: $ {(descExtraForm.prendas||[]).reduce((s,p)=>s+p.precio*(p.cantidad||1)+(p.estampado||0),0).toLocaleString('es-UY')}
                    </div>
                  )}
                </>)}
                <div className="form-group" style={{marginTop:8}}>
                  <label className="field-label">Observaciones</label>
                  <textarea className="field-input" rows={2} placeholder="Opcional…" value={descExtraForm.observaciones||''} onChange={e=>setDescExtraForm(p=>({...p,observaciones:e.target.value}))} style={{resize:'vertical',fontFamily:'inherit',fontSize:13}} />
                </div>
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={()=>setDescExtraModal(false)}>Cancelar</button>
                <button className="btn btn-dark" onClick={saveDescExtra}>Guardar</button>
              </div>
            </div>
          </div>
        )}
        {/* Modal: Resumen descuentos por jugador (receptor) */}
        {repResumen && (() => {
          const MESES_ES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
          const repsValidas = db.reposiciones||[]
          const mesesMap = {}
          repsValidas.forEach(r => {
            const key = cicloKey(r.fechaPartido||r.fecha||'') || '?'
            if (!mesesMap[key]) mesesMap[key] = []
            mesesMap[key].push(r)
          })
          const mesActualKey = cicloKey(today())
          if (!mesesMap[mesActualKey]) mesesMap[mesActualKey] = []
          const mesesOrdenados = Object.keys(mesesMap).sort((a,b)=>{
            const [ma,ya] = a.split('/').map(Number)
            const [mb,yb] = b.split('/').map(Number)
            return ya!==yb ? ya-yb : ma-mb
          })
          const mesMostrado = (resumenMesSel && mesesMap[resumenMesSel]) ? resumenMesSel : (mesesMap[mesActualKey] ? mesActualKey : mesesOrdenados[mesesOrdenados.length-1])
          const calcMes = mesKey => {
            const repsDelMes = mesesMap[mesKey] || []
            const extrasDelMes = (db.descExtras||[]).filter(e => cicloKey(e.fecha)===mesKey)
            const jugMapMes = {}
            ;(db.plantel||[]).filter(p=>p.nombre?.trim().toLowerCase()!=='libre').forEach(p => {
              jugMapMes[p.nombre.trim()] = {numero:p.numero||'—', nombre:p.nombre.trim()}
            })
            repsDelMes.forEach(r => (r.jugadores||[]).forEach(j => {
              if (!jugMapMes[j.nombre]) jugMapMes[j.nombre] = {numero:j.numero||'—', nombre:j.nombre}
            }))
            extrasDelMes.forEach(e => { if (!jugMapMes[e.jugadorNombre]) jugMapMes[e.jugadorNombre] = {numero:e.jugadorNumero||'—', nombre:e.jugadorNombre} })
            const jugsMes = Object.values(jugMapMes).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
            const getCam = nombre => repsDelMes.reduce((acc,r)=>{const j=(r.jugadores||[]).find(x=>x.nombre===nombre);return acc+(j?getDescCam(j):0)},0)
            const getSht = nombre => repsDelMes.reduce((acc,r)=>{const j=(r.jugadores||[]).find(x=>x.nombre===nombre);return acc+(j?getDescSht(j):0)},0)
            const getExtras = nombre => extrasDelMes.filter(e=>e.jugadorNombre===nombre).reduce((acc,e)=>acc+e.precio*(e.cantidad||1)+(e.estampado||0),0)
            const filas = jugsMes.map(j=>({...j,cam:getCam(j.nombre),sht:getSht(j.nombre),extras:getExtras(j.nombre)})).map(f=>({...f,desc:f.cam*PRECIO_DESC_CAMISETA+f.sht*PRECIO_DESC_SHORT+f.extras})).filter(f=>f.desc>0)
            const totCam = filas.reduce((s,f)=>s+f.cam,0)
            const totSht = filas.reduce((s,f)=>s+f.sht,0)
            const totExtras = filas.reduce((s,f)=>s+f.extras,0)
            const totDesc = filas.reduce((s,f)=>s+f.desc,0)
            return {filas, totCam, totSht, totExtras, totDesc}
          }
          const {filas, totCam, totSht, totExtras, totDesc} = mesMostrado ? calcMes(mesMostrado) : {filas:[],totCam:0,totSht:0,totExtras:0,totDesc:0}
          const mesNombreMostrado = mesMostrado ? cicloLabel(mesMostrado) : ''
          const datosPorMes = mesesOrdenados.map(mesKey => {
            const mesNombre = cicloLabel(mesKey)
            const {filas, totCam, totSht, totExtras, totDesc} = calcMes(mesKey)
            return {mesKey, mesNombre, filas, totCam, totSht, totExtras, totDesc}
          })
          const exportResumenExcel = async () => {
            const wb = new ExcelJS.Workbook()
            const YELLOW   = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
            const GRAY_H   = {type:'pattern',pattern:'solid',fgColor:{argb:'FFD9D9D9'}}
            const DARK     = {type:'pattern',pattern:'solid',fgColor:{argb:'FF121212'}}
            const FILL_WHT = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFFFFF'}}
            const FILL_ALT = {type:'pattern',pattern:'solid',fgColor:{argb:'FFF9F9F7'}}
            const FILL_DESC= {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFF2CC'}}
            const MONEY_FMT = '"$" #,##0'
            const F_BOLD   = {name:'Calibri',size:10,bold:true}
            const F_NORM   = {name:'Calibri',size:10}
            const F_WITE   = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFFFFF'}}
            const F_YWHI   = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFD966'}}
            const CENTER   = {horizontal:'center',vertical:'middle'}
            const LEFT     = {horizontal:'left',vertical:'middle'}
            const BORDER   = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
            const s = (cell,fill,font,align) => { cell.fill=fill; cell.font=font; cell.alignment=align||CENTER; cell.border=BORDER }
            ;[{mesKey:mesMostrado,mesNombre:mesNombreMostrado,filas}].forEach(({mesKey, mesNombre, filas}) => {
              const hasDesc = rep => (rep.jugadores||[]).some(j => getDescCam(j) > 0 || getDescSht(j) > 0)
              const reps = (mesesMap[mesKey]||[]).filter(hasDesc).sort((a,b)=>{
                const toD = str => { const p=(str||'').split('/'); return p.length===3?new Date(`${p[2]}-${p[1].padStart(2,'0')}-${p[0].padStart(2,'0')}`):new Date(0) }
                return toD(a.fechaPartido||a.fecha)-toD(b.fechaPartido||b.fecha)
              })
              const nombreHoja = mesNombre.replace(/[\\/:*?"<>|[\]]/g,'-').slice(0,31)||'Mes'
              const ws = wb.addWorksheet(nombreHoja)
              const extrasCols = 2 // EXTRAS + DESCUENTO al final
              const totalCols = 2 + reps.length*2 + extrasCols
              ws.columns = [{width:7},{width:24},...reps.flatMap(()=>[{width:11},{width:9}]),{width:12},{width:13}]
              // Fila 1: título del mes
              ws.mergeCells(1,1,1,totalCols)
              const tCell=ws.getCell(1,1); tCell.value=mesNombre.toUpperCase(); s(tCell,DARK,F_YWHI)
              ws.getRow(1).height=20
              // Cabeceras fusionadas: JUGADOR (A2:B4), EXTRAS (K2:K4), DESCUENTO TOTAL (L2:L4)
              ws.mergeCells(2,1,4,2)
              const jugCell=ws.getCell(2,1); jugCell.value='JUGADOR'; s(jugCell,YELLOW,F_BOLD,LEFT)
              ws.mergeCells(2,totalCols-1,4,totalCols-1)
              const extCell=ws.getCell(2,totalCols-1); extCell.value='EXTRAS'; s(extCell,YELLOW,F_BOLD)
              ws.mergeCells(2,totalCols,4,totalCols)
              const dHCell=ws.getCell(2,totalCols); dHCell.value='DESCUENTO TOTAL'; s(dHCell,YELLOW,F_BOLD); dHCell.alignment={horizontal:'center',vertical:'middle',wrapText:true}
              // Fila 2: fechas (por partido)
              reps.forEach((rep,i)=>{
                const col=3+i*2
                ws.mergeCells(2,col,2,col+1)
                const c=ws.getCell(2,col); c.value=rep.fechaPartido||rep.fecha||'—'; s(c,YELLOW,F_BOLD)
              })
              ws.getRow(2).height=18
              // Fila 3: rivales (por partido)
              reps.forEach((rep,i)=>{
                const col=3+i*2
                ws.mergeCells(3,col,3,col+1)
                const rival=(rep.concepto||'').replace(/^Reposici[oó]n\.?\s*(vs\.?\s*)?/i,'').trim()||rep.torneo||'—'
                const c=ws.getCell(3,col); c.value=rival; s(c,YELLOW,F_BOLD)
              })
              ws.getRow(3).height=18
              // Fila 4: CAMISETA/SHORT (por partido)
              reps.forEach((_,i)=>{
                ;['CAMISETA','SHORT'].forEach((h,j)=>{ const c=ws.getCell(4,3+i*2+j); c.value=h; s(c,YELLOW,F_BOLD) })
              })
              ws.getRow(4).height=18
              // Solo jugadores con descuentos reales
              const filasExcel=filas.filter(f=>f.desc>0)
              filasExcel.forEach((f,rowIdx)=>{
                const r=ws.getRow(rowIdx+5); r.height=16
                const fill=rowIdx%2===0?FILL_WHT:FILL_ALT
                const c1=r.getCell(1); c1.value=f.numero||'—'; s(c1,fill,F_NORM)
                const c2=r.getCell(2); c2.value=f.nombre; s(c2,fill,F_NORM,LEFT)
                reps.forEach((rep,i)=>{
                  const jj=(rep.jugadores||[]).find(x=>x.nombre===f.nombre)
                  const cam=jj?getDescCam(jj):0
                  const sht=jj?getDescSht(jj):0
                  const cCam=r.getCell(3+i*2); cCam.value=cam||''; s(cCam,fill,F_NORM)
                  const cSht=r.getCell(4+i*2); cSht.value=sht||''; s(cSht,fill,F_NORM)
                })
                const cExt=r.getCell(totalCols-1); cExt.value=f.extras||0; cExt.numFmt=MONEY_FMT; s(cExt,fill,F_NORM)
                const cDesc=r.getCell(totalCols); cDesc.value=f.desc||0; cDesc.numFmt=MONEY_FMT; s(cDesc,FILL_DESC,F_BOLD)
              })
              // Total
              const totN=filasExcel.length+5
              ws.mergeCells(totN,1,totN,totalCols-1)
              const tR=ws.getRow(totN); tR.height=20
              const tcell=tR.getCell(1); tcell.value='TOTAL DESCUENTOS'; s(tcell,DARK,F_YWHI)
              const tDesc=filasExcel.reduce((sum,f)=>sum+f.desc,0)
              const tdCell=tR.getCell(totalCols); tdCell.value=tDesc; tdCell.numFmt=MONEY_FMT; s(tdCell,DARK,F_YWHI)
            })
            const buf = await wb.xlsx.writeBuffer()
            const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
            const url = URL.createObjectURL(blob)
            const a = document.createElement('a'); a.href=url; a.download=`Descuentos ${mesNombreMostrado.replace(/\s+\d{4}$/,'').replace(/\s*-\s*/,'-')}.xlsx`; a.click()
            URL.revokeObjectURL(url)
          }
          return (
            <div className="modal-backdrop" onClick={()=>setRepResumen(null)}>
              <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:580,width:'96%'}}>
                <div className="modal-header">
                  <div className="modal-title">Descuentos — {mesNombreMostrado}</div>
                  <button className="modal-close" onClick={()=>setRepResumen(null)}>×</button>
                </div>
                <div className="modal-body" style={{padding:0}}>
                  {mesesOrdenados.length === 0
                    ? <div style={{padding:32,textAlign:'center',color:'#888',fontSize:14}}>Sin datos</div>
                    : <>
                      {mesesOrdenados.length > 1 && (
                        <div style={{display:'flex',gap:6,flexWrap:'wrap',padding:'10px 16px',borderBottom:'1px solid #ECECE8',background:'#F8F8F4'}}>
                          {mesesOrdenados.map(key => {
                            const label = cicloLabel(key)
                            const activo = key === mesMostrado
                            return (
                              <button key={key} onClick={e=>{e.stopPropagation();setResumenMesSel(key)}}
                                style={{padding:'5px 12px',borderRadius:20,border:'1.5px solid',fontSize:12,fontWeight:700,cursor:'pointer',
                                  borderColor:activo?'#121212':'#D0D0CC',
                                  background:activo?'#121212':'#fff',
                                  color:activo?'#f2cb12':'#5a5a52'}}>
                                {label}
                              </button>
                            )
                          })}
                        </div>
                      )}
                      <div style={{maxHeight:'55vh',overflowY:'auto'}}>
                        <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                          <thead>
                            <tr style={{background:'#2a2a2a',color:'#f2cb12'}}>
                              <th style={{padding:'6px 12px',textAlign:'left',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>JUGADOR</th>
                              <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>CAMISETAS</th>
                              <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>SHORTS</th>
                              <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>EXTRAS</th>
                              <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>DESCUENTO</th>
                            </tr>
                          </thead>
                          <tbody>
                            {filas.length === 0
                              ? <tr><td colSpan={5} style={{padding:'28px 0',textAlign:'center',color:'#8a8a82',fontSize:13}}>Sin descuentos este mes.</td></tr>
                              : filas.map((f,i)=>(
                                <tr key={i} style={{borderBottom:'1px solid #F0F0EC',background:i%2===0?'#fff':'#FAFAF8'}}>
                                  <td style={{padding:'7px 12px',fontWeight:500,whiteSpace:'nowrap',cursor:'pointer'}} onClick={()=>setRankingDetalle(f.nombre)}>
                                    <span style={{fontFamily:'IBM Plex Mono,monospace',color:'#121212',marginRight:8,fontSize:11}}>{f.numero}</span>
                                    <span style={{textDecoration:'underline',textDecorationStyle:'dotted',textUnderlineOffset:3}}>{f.nombre}</span>
                                  </td>
                                  <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.cam}</td>
                                  <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.sht}</td>
                                  <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.extras>0?`$ ${f.extras.toLocaleString('es-UY')}`:'-'}</td>
                                  <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,background:'#FFF8D6'}}>$ {f.desc.toLocaleString('es-UY')}</td>
                                </tr>
                              ))
                            }
                            <tr style={{background:'#121212'}}>
                              <td style={{padding:'7px 12px',fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#f2cb12'}}>TOTAL</td>
                              <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totCam}</td>
                              <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totSht}</td>
                              <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totExtras>0?`$ ${totExtras.toLocaleString('es-UY')}`:'-'}</td>
                              <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>$ {totDesc.toLocaleString('es-UY')}</td>
                            </tr>
                          </tbody>
                        </table>
                      </div>
                    </>
                  }
                </div>
                <div className="modal-footer">
                  <button className="btn btn-ghost" onClick={()=>setRepResumen(null)}>Cerrar</button>
                  <button className="btn btn-ghost" style={{border:'1px solid #2d6a4f',color:'#2d6a4f'}} disabled={mesesOrdenados.length===0} onClick={exportResumenExcel}>↓ Excel</button>
                </div>
              </div>
            </div>
          )
        })()}

        {talleDetalle && (() => {
          const esCam = talleDetalle.campo === 'talleCamiseta'
          const lista = (db.plantel||[])
            .filter(j => j.nombre.trim().toLowerCase() !== 'libre' && j[talleDetalle.campo] === talleDetalle.talle)
            .sort((a,b) => (Number(a.numero)||0) - (Number(b.numero)||0))
          return (
            <div className="modal-backdrop" onClick={() => setTalleDetalle(null)}>
              <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:380,width:'96%'}}>
                <div className="modal-header">
                  <div className="modal-title">{esCam ? 'Camiseta' : 'Short'} talle {talleDetalle.talle}</div>
                  <button className="modal-close" onClick={() => setTalleDetalle(null)}>×</button>
                </div>
                <div className="modal-body" style={{padding:0}}>
                  {lista.map(j => (
                    <div key={j.id} style={{display:'flex',alignItems:'center',gap:12,padding:'10px 20px',borderBottom:'1px solid #ECECE8',
                      background: j.posicion === 'Golero' ? '#A5D6A7' : undefined}}>
                      <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,width:28,flexShrink:0}}>{j.numero||'—'}</span>
                      <span style={{fontWeight:700,fontSize:14,textTransform:'uppercase'}}>{j.nombre}</span>
                      <span style={{marginLeft:'auto',fontSize:11,color:'#8a8a82'}}>{j.posicion||'Jugador'}</span>
                    </div>
                  ))}
                  {lista.length === 0 && <div style={{padding:24,textAlign:'center',color:'#8a8a82'}}>Sin jugadores.</div>}
                </div>
                <div className="modal-footer">
                  <button className="btn btn-ghost" onClick={() => setTalleDetalle(null)}>Cerrar</button>
                </div>
              </div>
            </div>
          )
        })()}

        {plantelModal && (
          <div className="modal-backdrop" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>
            <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <div className="modal-title">
                  {plantelModalSection === 'juego' ? 'Editar — Indumentaria de juego'
                   : plantelModalSection === 'entrenamiento' ? 'Editar — Indumentaria entrenamiento'
                   : plantelModalSection === 'casual' ? 'Editar — Indumentaria casual'
                   : plantelForm.id !== null ? 'Editar jugador' : 'Agregar jugador'}
                </div>
                <button className="modal-close" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>×</button>
              </div>
              <div className="modal-body">
                <div style={{display:'flex',gap:12}}>
                  <div className="form-group" style={{width:80}}>
                    <label className="field-label">Número</label>
                    <input className="field-input mono" type="number" min="1" max="99" value={plantelForm.numero}
                      onChange={e => setPlantelForm(p=>({...p,numero:e.target.value}))}
                      placeholder="10" style={{textAlign:'center'}} readOnly={!!plantelModalSection} />
                  </div>
                  <div className="form-group" style={{flex:1}}>
                    <label className="field-label">Nombre completo</label>
                    <input className="field-input" value={plantelForm.nombre}
                      onChange={e => setPlantelForm(p=>({...p,nombre:e.target.value}))}
                      placeholder="Ej. Maximiliano Olivera" autoFocus readOnly={!!plantelModalSection} />
                  </div>
                </div>
                {!plantelModalSection && (
                  <div style={{display:'flex',gap:8,marginTop:4}}>
                    {['Jugador','Golero'].map(pos => (
                      <button key={pos} type="button"
                        onClick={() => setPlantelForm(p=>({...p,posicion:pos}))}
                        style={{flex:1,padding:'8px 0',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:13,cursor:'pointer',
                          borderColor: plantelForm.posicion===pos ? '#f2cb12' : '#ECECE8',
                          background: plantelForm.posicion===pos ? '#FFF8D6' : '#fff',
                          color: plantelForm.posicion===pos ? '#7a5800' : '#8a8a82'}}>
                        {pos}
                      </button>
                    ))}
                  </div>
                )}
                {(!plantelModalSection || plantelModalSection === 'juego') && (
                  <div style={{display:'flex',gap:12,marginTop:4}}>
                    <div className="form-group" style={{flex:1}}>
                      <label className="field-label">Talle Camiseta</label>
                      <select className="field-input" value={plantelForm.talleCamiseta} onChange={e => setPlantelForm(p=>({...p,talleCamiseta:e.target.value}))}>
                        {TALLES_ADULTO.map(t => <option key={t} value={t}>{t}</option>)}
                      </select>
                    </div>
                    <div className="form-group" style={{flex:1}}>
                      <label className="field-label">Talle Short</label>
                      <select className="field-input" value={plantelForm.talleShort} onChange={e => setPlantelForm(p=>({...p,talleShort:e.target.value}))}>
                        {TALLES_ADULTO.map(t => <option key={t} value={t}>{t}</option>)}
                      </select>
                    </div>
                  </div>
                )}
                {(!plantelModalSection || plantelModalSection === 'entrenamiento') && (
                  <div style={{borderTop:'1px solid #ECECE8',marginTop:12,paddingTop:10}}>
                    <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>ENTRENAMIENTO</div>
                    <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'8px 12px'}}>
                      {[['remera','Remera'],['buzo','Buzo'],['camperaLluvia','Camp. lluvia'],['short','Short'],['pantalon','Pantalón'],['remeraTermica','Rem. térmica'],['calza','Calza']].map(([k,label])=>(
                        <div key={k}>
                          <label style={{fontSize:11,color:'#8a8a82',display:'block',marginBottom:2}}>{label}</label>
                          <select style={{width:'100%',padding:'5px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                            value={(plantelForm.tallesEntrenamiento||{})[k]||''}
                            onChange={e=>setPlantelForm(p=>({...p,tallesEntrenamiento:{...(p.tallesEntrenamiento||{}),[k]:e.target.value}}))}>
                            <option value="">—</option>
                            {TALLES_ADULTO.map(t=><option key={t} value={t}>{t}</option>)}
                          </select>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
                {(!plantelModalSection || plantelModalSection === 'casual') && (
                  <div style={{borderTop:'1px solid #ECECE8',marginTop:12,paddingTop:10}}>
                    <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>CASUAL</div>
                    <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'8px 12px'}}>
                      {[['remera','Remera'],['campera','Campera'],['pantalon','Pantalón'],['short','Short']].map(([k,label])=>(
                        <div key={k}>
                          <label style={{fontSize:11,color:'#8a8a82',display:'block',marginBottom:2}}>{label}</label>
                          <select style={{width:'100%',padding:'5px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                            value={(plantelForm.tallesCasual||{})[k]||''}
                            onChange={e=>setPlantelForm(p=>({...p,tallesCasual:{...(p.tallesCasual||{}),[k]:e.target.value}}))}>
                            <option value="">—</option>
                            {TALLES_ADULTO.map(t=><option key={t} value={t}>{t}</option>)}
                          </select>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>Cancelar</button>
                <button className="btn btn-dark" onClick={savePlantelJugador}>Guardar</button>
              </div>
            </div>
          </div>
        )}

        {/* Toast */}
        {/* Modal: Detalle jugador en descuentos (receptor) */}
        {rankingDetalle && (() => {
          const nombre = rankingDetalle
          const jug = (db.plantel||[]).find(j => j.nombre?.trim().toLowerCase() === nombre.toLowerCase())
          const filas = (db.reposiciones||[]).flatMap(r => {
            const j = (r.jugadores||[]).find(jj => jj.nombre?.trim().toLowerCase() === nombre.toLowerCase())
            if (!j) return []
            const cam = getDescCam(j)
            const sht = getDescSht(j)
            if (cam === 0 && sht === 0) return []
            return [{label: r.concepto||'Sin nombre', fecha: r.fecha||'', torneo: r.torneo||'', cam, sht, monto: cam*PRECIO_CAMISETA + sht*PRECIO_SHORT}]
          })
          const totCam = filas.reduce((s,f)=>s+f.cam,0)
          const totSht = filas.reduce((s,f)=>s+f.sht,0)
          const totMonto = filas.reduce((s,f)=>s+f.monto,0)
          const extrasJug = (db.descExtras||[]).filter(e => e.jugadorNombre?.trim().toLowerCase() === nombre.toLowerCase())
          const totExtrasItems = extrasJug.reduce((s,e) => s + e.precio*(e.cantidad||1)+(e.estampado||0), 0)
          return (
            <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.5)',zIndex:1100,display:'flex',alignItems:'center',justifyContent:'center'}} onClick={()=>setRankingDetalle(null)}>
              <div style={{background:'#fff',borderRadius:12,padding:28,minWidth:360,maxWidth:500,boxShadow:'0 8px 32px rgba(0,0,0,0.18)',maxHeight:'80vh',display:'flex',flexDirection:'column'}} onClick={e=>e.stopPropagation()}>
                <div style={{display:'flex',alignItems:'baseline',gap:10,marginBottom:4}}>
                  {jug?.numero && <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:22,color:'#121212'}}>{jug.numero}</span>}
                  <span style={{fontWeight:700,fontSize:16,textTransform:'uppercase'}}>{nombre}</span>
                </div>
                <div style={{fontSize:12,color:'#999',marginBottom:16}}>{jug?.posicion||''}</div>
                <div style={{overflowY:'auto',flex:1}}>
                  <table style={{width:'100%',borderCollapse:'collapse',tableLayout:'fixed'}}>
                    <colgroup><col style={{width:'auto'}}/><col style={{width:52}}/><col style={{width:52}}/><col style={{width:80}}/></colgroup>
                    <thead>
                      <tr style={{borderBottom:'2px solid #ECECE8'}}>
                        <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'left'}}>REPOSICIÓN</th>
                        <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'center'}}>CAM</th>
                        <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'center'}}>SHO</th>
                        <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'right'}}>MONTO</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filas.length === 0
                        ? <tr><td colSpan={4} style={{color:'#999',fontSize:13,padding:'20px 0',textAlign:'center'}}>Sin registros</td></tr>
                        : filas.map((f,i) => (
                          <tr key={i} style={{borderBottom:'1px solid #ECECE8'}}>
                            <td style={{padding:'7px 8px 7px 0',verticalAlign:'middle'}}>
                              {f.fecha && <div style={{fontSize:11,fontWeight:700,color:'#121212',marginBottom:1}}>{f.fecha}</div>}
                              <div style={{fontWeight:500,fontSize:12,textTransform:'uppercase',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',color:'#555'}}>{f.label}{f.torneo ? ` · ${f.torneo}` : ''}</div>
                            </td>
                            <td style={{padding:'7px 4px',textAlign:'center',fontWeight:700,fontSize:13,verticalAlign:'middle'}}>{f.cam}</td>
                            <td style={{padding:'7px 4px',textAlign:'center',fontWeight:700,fontSize:13,verticalAlign:'middle'}}>{f.sht}</td>
                            <td style={{padding:'7px 0 7px 4px',fontFamily:'IBM Plex Mono,monospace',fontSize:12,fontWeight:600,textAlign:'right',whiteSpace:'nowrap',verticalAlign:'middle'}}>$ {f.monto.toLocaleString('es-UY')}</td>
                          </tr>
                        ))
                      }
                    </tbody>
                    <tfoot>
                      <tr style={{borderTop:'2px solid #121212'}}>
                        <td style={{padding:'8px 8px 0 0',fontWeight:700,fontSize:12}}>TOTAL</td>
                        <td style={{padding:'8px 4px 0',textAlign:'center'}}><span style={{fontWeight:700,fontSize:14,background:'#f2cb12',borderRadius:20,padding:'2px 6px'}}>{totCam}</span></td>
                        <td style={{padding:'8px 4px 0',textAlign:'center'}}><span style={{fontWeight:700,fontSize:14,background:'#f2cb12',borderRadius:20,padding:'2px 6px'}}>{totSht}</span></td>
                        <td style={{padding:'8px 0 0 4px',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,textAlign:'right',whiteSpace:'nowrap'}}>$ {totMonto.toLocaleString('es-UY')}</td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
                {extrasJug.length > 0 && (<>
                  <div style={{fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',paddingTop:12,paddingBottom:4,borderBottom:'2px solid #ECECE8',marginTop:8}}>DESCUENTOS EXTRA</div>
                  <div style={{overflowY:'auto',maxHeight:160}}>
                    {extrasJug.map((e,i) => (
                      <div key={i} style={{display:'grid',gridTemplateColumns:'1fr auto',gap:'0 10px',alignItems:'center',padding:'6px 0',borderBottom:'1px solid #ECECE8'}}>
                        <div>
                          {e.fecha && <div style={{fontSize:11,fontWeight:700,color:'#121212',marginBottom:1}}>{e.fecha}</div>}
                          <div style={{fontWeight:500,fontSize:12,color:'#555',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{e.articulo}{(e.cantidad||1)>1?` × ${e.cantidad}`:''}</div>
                        </div>
                        <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:12,fontWeight:600,textAlign:'right',whiteSpace:'nowrap'}}>$ {(e.precio*(e.cantidad||1)).toLocaleString('es-UY')}</span>
                      </div>
                    ))}
                  </div>
                  <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'8px 0 0',borderTop:'2px solid #121212',marginTop:4}}>
                    <span style={{fontWeight:700,fontSize:12}}>TOTAL EXTRAS</span>
                    <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,whiteSpace:'nowrap'}}>$ {totExtrasItems.toLocaleString('es-UY')}</span>
                  </div>
                </>)}
                <button onClick={()=>setRankingDetalle(null)} style={{marginTop:16,width:'100%',padding:'9px 0',border:'1px solid #D0D0CC',borderRadius:8,background:'#fff',cursor:'pointer',fontSize:13,color:'#666'}}>Cerrar</button>
              </div>
            </div>
          )
        })()}


        {modal === 'cambiar-pass' && (
          <div className="modal-overlay" onClick={closeModal}>
            <div className="modal-box" onClick={e=>e.stopPropagation()} style={{maxWidth:400}}>
              <div className="modal-header">
                <div className="modal-title">Cambiar contraseña</div>
                <button className="modal-close" onClick={closeModal}>✕</button>
              </div>
              <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
                <div className="form-group">
                  <label className="field-label">CONTRASEÑA ACTUAL</label>
                  <input className="field-input" type="password" value={changePassForm.current} onChange={e=>setChangePassForm(p=>({...p,current:e.target.value,err:''}))} placeholder="••••••••" />
                </div>
                <div className="form-group">
                  <label className="field-label">NUEVA CONTRASEÑA</label>
                  <input className="field-input" type="password" value={changePassForm.newPass} onChange={e=>setChangePassForm(p=>({...p,newPass:e.target.value,err:''}))} placeholder="Mín. 6 caracteres" />
                </div>
                <div className="form-group">
                  <label className="field-label">REPETIR NUEVA CONTRASEÑA</label>
                  <input className="field-input" type="password" value={changePassForm.newPass2} onChange={e=>setChangePassForm(p=>({...p,newPass2:e.target.value,err:''}))} placeholder="••••••••" />
                </div>
                {changePassForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{changePassForm.err}</div>}
                <button className="btn btn-dark" style={{width:'100%',justifyContent:'center',height:42}} onClick={doChangePass}>Guardar contraseña</button>
              </div>
            </div>
          </div>
        )}

        {toast && (
          <div className="toast">
            <span className="toast-dot"/>
            {toast}
          </div>
        )}
        </div>
        </div>
      </div>
    )
  }

  return (
    <div className="app-shell">
      {syncBanner && (
        <div style={{position:'fixed',top:0,left:0,right:0,zIndex:9999,background:'#e8a000',color:'#1a1a1a',display:'flex',alignItems:'center',justifyContent:'center',gap:12,padding:'9px 16px',fontSize:13,fontWeight:600,boxShadow:'0 2px 8px rgba(0,0,0,.3)'}}>
          <span>⚠ Hay cambios realizados por otro usuario</span>
          <button onClick={doLoadSync} style={{background:'#1a1a1a',color:'#f2cb12',border:'none',borderRadius:6,padding:'4px 14px',cursor:'pointer',fontSize:12,fontWeight:700}}>Sincronizar</button>
          <button onClick={dismissSyncBanner} style={{background:'none',border:'none',color:'#1a1a1a',cursor:'pointer',fontSize:18,lineHeight:1,padding:'0 2px'}}>✕</button>
        </div>
      )}
      {/* Mobile overlay */}
      <div className={`mobile-overlay${sidebarOpen?' open':''}`} onClick={() => setSidebarOpen(false)} />

      {/* Sidebar */}
      <aside className={`sidebar${sidebarOpen?' open':''}`}>
        <div className="sidebar-logo">
          <img src="/escudo_marca.png" alt="Club Atlético Peñarol" />
          <div className="sidebar-logo-text">
            <div className="name">CLUB ATLÉTICO PEÑAROL</div>
            <div className="sub">CAMPEÓN DEL SIGLO</div>
          </div>
        </div>
        <nav className="sidebar-nav">
          {/* PANEL PRINCIPAL top-level */}
          {(() => { const isActive = view==='panel'; return (
            <button className={`nav-item${isActive?' active':''}`} onClick={() => goView('panel')}>
              <span className="nav-dot" />
              PANEL PRINCIPAL
            </button>
          )})()}
          {/* Grupo DEPÓSITO */}
          {(() => { const isGrpActive = ['inventario','detalle','entregas','movimientos','receptores','utileria'].includes(view); return (
            <button className={`nav-item${isGrpActive?' active':''}`} onClick={() => setDepositosOpen(o => !o)}>
              <span className="nav-dot" />
              DEPÓSITO
              <span style={{marginLeft:'auto',fontSize:10,opacity:0.6}}>{depositosOpen ? '▾' : '▸'}</span>
            </button>
          )})()}
          {depositosOpen && [['inventario','INVENTARIO'],['entregas','ENTREGAS'],['movimientos','MOVIMIENTOS'],['receptores','RECEPTORES'],...(!hideMoney?[['utileria','CAMISETAS UTILERÍA']]:[])] .map(([key,label]) => {
            const isActive = view===key||(key==='inventario'&&view==='detalle')
            return (
              <button key={key} className={`nav-item nav-item-sub${isActive?' active':''}`} onClick={() => goView(key)}>
                <span className="nav-dot" />
                {label}
              </button>
            )
          })}
          {/* Grupo REPOSICIÓN CAMISETAS */}
          {(() => { const isGrpActive = view==='reposiciones'; return (
            <button className={`nav-item${isGrpActive?' active':''}`} onClick={() => setReposicionesOpen(o=>!o)}>
              <span className="nav-dot" />
              REPOSICIÓN CAMISETAS
              <span style={{marginLeft:'auto',fontSize:10,opacity:0.6}}>{reposicionesOpen ? '▾' : '▸'}</span>
            </button>
          )})()}
          {reposicionesOpen && [
            ['reposiciones','REPOSICIONES Y DESCUENTOS'],
            ['extras','DESCUENTOS EXTRA'],
            ['plantel',`PLANTEL${(db.plantel||[]).filter(j=>j.nombre?.trim().toLowerCase()!=='libre').length>0?' ('+((db.plantel||[]).filter(j=>j.nombre?.trim().toLowerCase()!=='libre').length)+')':''}`],
          ].map(([k,l]) => (
            <button key={k} className={`nav-item nav-item-sub${view==='reposiciones'&&repTab===k?' active':''}`} onClick={() => { goView('reposiciones'); setRepTab(k); setSidebarOpen(false) }}>
              <span className="nav-dot" />
              {l}
            </button>
          ))}
          {/* Items top-level */}
          {[['contrato-puma','CONTRATO PUMA'],['prestamo-puma','INDUMENTARIA A PRÉSTAMO'],['usuarios-reg','USUARIOS REGISTRADOS']].map(([key,label]) => {
            const isActive = view===key
            return (
              <button key={key} className={`nav-item${isActive?' active':''}`} onClick={() => goView(key)}>
                <span className="nav-dot" />
                {label}
              </button>
            )
          })}
        </nav>
        <div style={{flex:1}} />
        <div style={{padding:'14px 18px 12px',borderTop:'1px solid #1e1e1e'}}>
          <img src="/iconos_penarol.png" alt="Peñarol" style={{width:'100%',display:'block',opacity:.9}} />
        </div>
        <div className="sidebar-user" style={{flexDirection:'column',gap:10}}>
          <div style={{display:'flex',alignItems:'center',gap:11,minWidth:0}} title={`${currentUser?.displayName || session}\n${session}`}>
            <div className="user-avatar" style={{flexShrink:0}}>{ini(currentUser?.displayName || session || '')}</div>
            <div style={{flex:1,minWidth:0}}>
              <div className="user-name" style={{overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{currentUser?.displayName || session}</div>
              <div className="user-role" style={{overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{session}</div>
            </div>
          </div>
          <div style={{display:'flex',justifyContent:'flex-end',gap:2}}>
            <button title="Sincronizar con servidor" onClick={() => { if (!puedeGuardar) { doLoadSync(); return } setSaveStatus('saving'); showToast('Guardando…'); saveToSupabase(db, true).then(ok => { if (ok) { setSaveStatus('saved'); showToast('Datos sincronizados.') } else { setSaveStatus('error'); showToast(savesBlocked ? 'Sincronizá primero — hay cambios de otro usuario.' : 'Error al sincronizar. Verificá la conexión.') } }) }} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:18,padding:'0 6px'}}>↺</button>
            <button title="Cambiar contraseña" onClick={()=>{setChangePassForm({current:'',newPass:'',newPass2:'',err:''});setModal('cambiar-pass')}} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:16,padding:'0 6px'}}>🔑</button>
            <button title="Gestionar usuarios" onClick={openUserMgmt} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:18,padding:'0 6px'}}>⚙</button>
            <button title="Cerrar sesión" onClick={doLogout} style={{background:'none',border:'none',color:'#8a8a82',cursor:'pointer',fontSize:18,padding:'0 6px'}}>⏻</button>
          </div>
        </div>
      </aside>

      {/* Main */}
      <div className="main-area">
        <header className="topbar">
          <button className="hamburger" onClick={() => setSidebarOpen(o=>!o)} aria-label="Menú">
            <span/><span/><span/>
          </button>
          <div className="topbar-title">
            {{panel:'PANEL PRINCIPAL',inventario:'INVENTARIO',detalle:'DETALLE',entregas:'ENTREGAS',movimientos:'MOVIMIENTOS',receptores:'RECEPTORES','usuarios-reg':'USUARIOS REGISTRADOS',utileria:'CAMISETAS UTILERÍA',reposiciones:'REPOSICIÓN CAMISETAS','contrato-puma':'CONTRATO PUMA','prestamo-puma':'INDUMENTARIA A PRÉSTAMO'}[view]}
          </div>
          <div className="topbar-spacer" />
          {saveStatus !== 'idle' && saveStatus !== 'conflict' && saveStatus !== 'pending' && (
            <div className={'save-status save-status--' + saveStatus}>
              {saveStatus === 'saving' && <><span className="save-spin" aria-hidden="true" /> Guardando…</>}
              {saveStatus === 'saved' && '✓ Guardado'}
              {saveStatus === 'error' && '⚠ Sin guardar'}
              {saveStatus === 'blocked' && '⏸ Pausado'}
            </div>
          )}
          <div className="search-box">
            <span className="search-icon" />
            <input
              value={view==='entregas' ? delFilterPersona : view==='utileria' ? utiFilterJugador : search}
              onChange={e => {
                if (view==='entregas') { setDelFilterPersona(e.target.value) }
                else if (view==='utileria') { setUtiFilterJugador(e.target.value) }
                else { setSearch(e.target.value); if((view==='panel'||view==='detalle')&&e.target.value) setView('inventario') }
              }}
              placeholder={view==='entregas' ? 'Buscar integrante…' : view==='utileria' ? 'Buscar jugador…' : 'Buscar artículo…'}
            />
          </div>
          {!isSoloVista && <button className="btn btn-ghost" onClick={openArticulo}>+<span className="btn-label"> Artículo</span></button>}
          {!isSoloVista && <button className="btn btn-ghost" onClick={openDevolucion}>↩<span className="btn-label"> Dev.</span></button>}
          {!isSoloVista && <button className="btn btn-yellow" onClick={openEntrega}>+<span className="btn-label"> Entrega</span></button>}
        </header>

        <div className="content">
          {/* PANEL */}
          {view === 'panel' && (
            <>
              {currentUser?.role !== 'admin-palacio' && <div className="kpi-grid">
                <div className="kpi-card"><div className="kpi-label">ARTÍCULOS</div><div className="kpi-value">{kpis.articulos}</div><div className="kpi-sub">referencias activas</div></div>

                <div className="kpi-card" style={{cursor:'pointer'}} onClick={()=>setShowUnidadesDesglose(true)}><div className="kpi-label">UNIDADES EN STOCK</div><div className="kpi-value">{kpis.unidades}</div><div className="kpi-sub">suma de todos los talles →</div></div>

                <div className="kpi-card"><div className="kpi-label">MONTO TOTAL EN ARTÍCULOS</div><div className="kpi-value" style={{fontSize:24}}>$ {kpis.valorStock.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</div></div>

              </div>}
              <div className="panel-grid">
                <div className="card">
                  <div className="card-header">
                    <div className="card-title">Reposición necesaria</div>
                    <div className="card-spacer"/>
                    <span className="badge low">{kpis.bajo} artículos</span>
                  </div>
                  {lowList.length === 0 && <div className="empty">Sin artículos bajo mínimo 🎉</div>}
                  {lowList.map(a => (
                    <div key={a.id} className="table-row clickable" style={{gridTemplateColumns:'1fr auto'}} onClick={() => openDetail(a.code)}>
                      <div>
                        <div style={{fontWeight:600,fontSize:13.5}}>{a.name}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82',fontFamily:'IBM Plex Mono,monospace'}}>{a.code}</div>
                      </div>
                      <div style={{textAlign:'right'}}>
                        {a.tallesBajo > 0 && <div style={{fontSize:12,color:'#C2473D',fontWeight:600}}>{a.tallesBajo} talle{a.tallesBajo>1?'s':''} por debajo</div>}
                        {a.tallesEnMin > 0 && <div style={{fontSize:12,color:'#b87000',fontWeight:600}}>{a.tallesEnMin} talle{a.tallesEnMin>1?'s':''} en el mínimo</div>}
                      </div>
                    </div>
                  ))}
                </div>
                {!isSoloVista && pendingSeparar.length > 0 && (
                  <div className="card" style={{border:'2px solid #F59E0B',marginBottom:16}}>
                    <div className="card-header">
                      <div className="card-title" style={{color:'#B45309'}}>⚠ Pedidos pendientes de separar</div>
                      <div className="card-spacer"/>
                      <span className="badge" style={{background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B'}}>{pendingSeparar.length}</span>
                      {!isSoloVista && pendingSeparar.some(d => !db.movimientos.some(m => m.delId === d.id)) && (
                        <button className="btn btn-ghost" style={{fontSize:11,padding:'3px 8px',color:'#B45309',border:'1px solid #F59E0B'}} onClick={migrarStockPendientes}>Descontar stock</button>
                      )}
                      <button className="back-link" style={{color:'#B45309',margin:0}} onClick={() => goView('entregas')}>Ver todas →</button>
                    </div>
                    {pendingSeparar.map(d => (
                      <div key={d.id} className="table-row" style={{gridTemplateColumns:'34px 1fr auto'}}>
                        <div className="avatar" style={{background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B',fontSize:13,fontWeight:800}}>!</div>
                        <div style={{minWidth:0}}>
                          <div style={{fontWeight:600,fontSize:13.5,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.persona}</div>
                          <div style={{fontSize:11.5,color:'#8a8a82'}}>{d.receptor}{d.disciplina?' · '+d.disciplina:''} · {d.lines.reduce((s,l)=>s+l.qty,0)} unidades</div>
                        </div>
                        <div style={{textAlign:'right',flexShrink:0}}>
                          <span style={{background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B',borderRadius:5,padding:'2px 8px',fontSize:11,fontWeight:700}}>Pend. separar</span>
                          <div style={{fontSize:11,color:'#8a8a82',marginTop:3}}>{d.fecha}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
                {isAdmin && (db.repoAlertas||[]).length > 0 && (
                  <div className="card" style={{border:'2px solid #F59E0B',marginBottom:16}}>
                    <div className="card-header">
                      <div className="card-title" style={{color:'#B45309'}}>⚠ Cambios en Reposiciones</div>
                      <div className="card-spacer"/>
                      <span className="badge" style={{background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B'}}>{(db.repoAlertas||[]).length}</span>
                      <button className="back-link" style={{color:'#B45309',margin:0}} onClick={() => goView('reposiciones')}>Ver →</button>
                    </div>
                    {(db.repoAlertas||[]).map(a => {
                      const verbo = a.tipo==='crear' ? 'agregó' : a.tipo==='editar' ? 'editó' : 'eliminó'
                      const accion = a.detalle || `${verbo} la reposición`
                      return (
                        <div key={a.id} className="table-row" style={{gridTemplateColumns:'34px 1fr auto'}}>
                          <div className="avatar" style={{background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B',fontSize:13,fontWeight:800}}>!</div>
                          <div style={{minWidth:0}}>
                            <div style={{fontWeight:600,fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>
                              {a.por} {verbo} «{a.concepto}»
                            </div>
                            <div style={{fontSize:11.5,color:'#8a8a82',marginTop:1}}>{accion}</div>
                          </div>
                          <div style={{textAlign:'right',flexShrink:0,fontSize:11,color:'#8a8a82',whiteSpace:'nowrap',marginLeft:8}}>{a.fecha}</div>
                        </div>
                      )
                    })}
                  </div>
                )}
                <div className="card">
                  <div className="card-header">
                    <div className="card-title">Entregas pendientes de respuesta</div>
                    <div className="card-spacer"/>
                    {pendingDeliveries.length > 0 && <span className="badge" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}}>{pendingDeliveries.length}</span>}
                    <button className="back-link" style={{color:'#9a7d00',margin:0}} onClick={() => goView('entregas')}>Ver todas →</button>
                  </div>
                  {pendingDeliveries.length === 0
                    ? <div className="empty">No hay entregas pendientes de confirmación.</div>
                    : pendingDeliveries.map(d => (
                      <div key={d.id} className="table-row" style={{gridTemplateColumns:'34px 1fr auto'}}>
                        <div className="avatar" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}}>{d.ini}</div>
                        <div style={{minWidth:0}}>
                          <div style={{fontWeight:600,fontSize:13.5,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.displayName}</div>
                          <div style={{fontSize:11.5,color:'#8a8a82'}}>
                            {d.lines.length} artículo{d.lines.length!==1?'s':''} · {d.totalUd} unidades
                          </div>
                        </div>
                        <div style={{textAlign:'right',flexShrink:0}}>
                          <span style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12',borderRadius:5,padding:'2px 8px',fontSize:11,fontWeight:700}}>Pendiente</span>
                          <div style={{fontSize:11,color:'#8a8a82',marginTop:3}}>{d.fecha}</div>
                        </div>
                      </div>
                    ))
                  }
                </div>
{!isReceptor && (() => {
                  const myPending = db.deliveries.filter(d => d.toUser === session && (d.status||'aceptado') === 'pendiente')
                  if (!myPending.length) return null
                  return (
                    <div className="card" style={{marginTop:16}}>
                      <div className="card-header">
                        <div className="card-title">Entregas pendientes de confirmación</div>
                        <div className="card-spacer"/>
                        <span className="badge" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}}>{myPending.length}</span>
                      </div>
                      {myPending.map(d => (
                        <div key={d.id} className="table-row" style={{gridTemplateColumns:'1fr auto'}}>
                          <div>
                            <div style={{fontWeight:600,fontSize:13.5}}>Entrega #{d.id} — {d.receptor}</div>
                            <div style={{fontSize:11.5,color:'#8a8a82'}}>{d.fecha} · {d.lines.length} artículo{d.lines.length!==1?'s':''}</div>
                          </div>
                          <div style={{display:'flex',gap:6}}>
                            <button onClick={()=>receptorAceptar(d.id)} style={{padding:'4px 10px',borderRadius:5,border:'none',cursor:'pointer',fontWeight:700,fontSize:11.5,background:'#2e9b5e',color:'#fff'}}>✓ Aceptar</button>
                            <button onClick={()=>setRechazarModal({delId:d.id,motivo:''})} style={{padding:'4px 10px',borderRadius:5,border:'1px solid #C2473D',cursor:'pointer',fontWeight:700,fontSize:11.5,background:'none',color:'#C2473D'}}>✕ Rechazar</button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )
                })()}
                {!isReceptor && !isSoloVista && pendingApprovals.length > 0 && (
                  <div className="card" style={{marginTop:16}}>
                    <div className="card-header">
                      <div className="card-title">Solicitudes de acceso pendientes</div>
                      <div className="card-spacer"/>
                      <span className="badge" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}}>{pendingApprovals.length}</span>
                      <button className="back-link" style={{color:'#9a7d00',margin:0}} onClick={() => goView('usuarios-reg')}>Ver →</button>
                    </div>
                    {pendingApprovals.map(u => (
                      <div key={u.username} className="table-row" style={{gridTemplateColumns:'34px 1fr auto'}}>
                        <div className="avatar" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12',opacity:.8}}>{ini(u.displayName||u.username)}</div>
                        <div style={{minWidth:0}}>
                          <div style={{fontWeight:600,fontSize:13.5,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{u.displayName||u.username}</div>
                          <div style={{fontSize:11.5,color:'#8a8a82'}}>{u.cargo}{u.categoria ? ' · '+u.categoria : ''}</div>
                        </div>
                        <div style={{display:'flex',gap:6,flexShrink:0}}>
                          <button onClick={()=>approveUser(u.username)} style={{padding:'4px 10px',borderRadius:5,border:'none',cursor:'pointer',fontWeight:700,fontSize:11.5,background:'#f2cb12',color:'#121212'}}>Aprobar</button>
                          <button onClick={()=>rejectUser(u.username)} style={{padding:'4px 10px',borderRadius:5,border:'1px solid #C2473D',cursor:'pointer',fontWeight:700,fontSize:11.5,background:'none',color:'#C2473D'}}>Rechazar</button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
                <div className="card">
                <div className="card-header">
                  <div className="card-title">⚠ Talles duplicados en múltiples ubicaciones</div>
                  <div className="card-spacer"/>
                  {dupList.length > 0 && <span className="badge" style={{background:'#FFF0C2',color:'#7a5800',border:'1px solid #f2cb12'}}>{dupList.length} artículo{dupList.length>1?'s':''}</span>}
                </div>
                {dupList.length === 0 && <div className="empty">No hay artículos en ubicaciones repetidas.</div>}
                {dupList.map(d => (
                  <div key={d.code} className="table-row clickable" style={{gridTemplateColumns:'1fr auto',cursor:'pointer'}} onClick={() => openDetail(d.code)}>
                    <div>
                      <div style={{fontWeight:600,fontSize:13.5}}>{d.name}</div>
                      <div style={{fontSize:11.5,color:'#8a8a82',fontFamily:'IBM Plex Mono,monospace'}}>{d.code}</div>
                    </div>
                    <div style={{textAlign:'right',display:'flex',flexDirection:'column',gap:3}}>
                      {d.tallesDup.map(t => (
                        <div key={t.talle} style={{fontSize:12,fontWeight:600,color:'#C2473D'}}>
                          Talle <b>{t.talle}</b>: {t.ubics.join(' · ')}
                        </div>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
              </div>
            </>
          )}

          {/* INVENTARIO */}
          {view === 'inventario' && (
            <>
              <div className="chips" style={{display:'flex',alignItems:'center',gap:8,flexWrap:'wrap'}}>
                {['Todas',...CATEGORIAS].map(c => (
                  <button key={c} className={`chip${cat===c?' active':''}`} onClick={() => setCat(c)}>{c}</button>
                ))}
                <select className="field-input" style={{height:32,fontSize:12.5,padding:'0 8px',minWidth:120,maxWidth:150}}
                  value={filterShelf} onChange={e => { setFilterShelf(e.target.value); setFilterUbic('') }}>
                  <option value="">Estantería…</option>
                  {numericShelves.map(s => <option key={s} value={s}>Estantería {s}</option>)}
                  {nonNumericUbics.length > 0 && numericShelves.length > 0 && <option disabled>──────────</option>}
                  {nonNumericUbics.map(u => <option key={u} value={u}>{u}</option>)}
                </select>
                {filterShelf && availableHeights.length > 0 && (
                  <select className="field-input" style={{height:32,fontSize:12.5,padding:'0 8px',minWidth:100,maxWidth:130}}
                    value={filterUbic} onChange={e => setFilterUbic(e.target.value)}>
                    <option value="">Toda la est.</option>
                    {availableHeights.map(h => <option key={h} value={filterShelf+h}>Altura {h}</option>)}
                  </select>
                )}
                {(filterShelf || filterUbic) && <button className="chip active" onClick={()=>{ setFilterShelf(''); setFilterUbic('') }}>× limpiar</button>}
                <div style={{flex:1}}/>
                <button className="btn btn-ghost" style={{fontSize:12.5,padding:'5px 12px'}} onClick={exportExcel}>↓ Exportar Excel</button>
              </div>
              <div className="card table-wrap">
                <div className="table-header inv-cols">
                  <div>CÓDIGO</div><div>ARTÍCULO</div><div className="inv-col-detalle">DETALLE</div>
                  <div className="inv-col-ubic">UBIC.</div>
                  <div className="inv-col-cat">CATEGORÍA</div>
                  <div className="inv-col-sizes">TALLES</div>
                  <div style={{textAlign:'right'}}>STOCK</div>
                  <div style={{textAlign:'center'}}>FOTO</div>
                  <div style={{textAlign:'right'}}>ESTADO</div>
                  <div className="inv-col-precio" style={{textAlign:'right'}}>PRECIO SOCIO</div>
                  <div/>
                </div>
                {invRows.map(r => (
                  <div key={r.code} className="table-row clickable inv-cols" onClick={() => openDetail(r.code)}>
                    <div className="mono" style={{fontSize:12.5,color:'#1a1a1a',fontWeight:500}}>{r.code}</div>
                    <div style={{fontWeight:600,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{r.name}</div>
                    <div className="inv-col-detalle" style={{fontSize:12,color:'#8a8a82',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{r.detalle||'—'}</div>
                    <div className="inv-col-ubic"><span className="ubic-badge">{r.ubic}</span></div>
                    <div className="inv-col-cat" style={{color:'#1a1a1a'}}>{r.cat}</div>
                    <div className="inv-col-sizes" style={{color:'#1a1a1a'}}>{r.sizesLabel}</div>
                    <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace'}}>{r.totalFmt}</div>
                    <div style={{textAlign:'center'}}>
                      {(() => { const ph = r.photos?.length ? r.photos : (r.photo ? [r.photo] : []); return ph.length
                        ? <button onClick={e=>{e.stopPropagation();setPhotoPreview({photos:ph,name:r.name,idx:0})}} style={{padding:'3px 9px',borderRadius:5,border:'1px solid #E0E0DA',background:'#F5F5F0',fontSize:11.5,fontWeight:600,cursor:'pointer',color:'#1a1a1a'}}>Ver foto{ph.length>1?` (${ph.length})`:''}</button>
                        : <span style={{color:'#ccc'}}>—</span> })()}
                    </div>
                    <div style={{textAlign:'right',display:'flex',gap:4,justifyContent:'flex-end',flexWrap:'wrap'}}>
                      {r.low && <span className="badge low">Bajo mín.</span>}
                    </div>
                    <div className="inv-col-precio mono" style={{textAlign:'right',fontSize:12.5,color:'#1a1a1a'}}>
                      {r.precio > 0 ? '$ '+r.precio.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2}) : '—'}
                    </div>
                    {!isSoloVista
                      ? <div onClick={e => e.stopPropagation()} style={{display:'flex',justifyContent:'center',alignItems:'center'}}>
                          <button title="Entrega múltiple"
                            onClick={() => { setCartPickerCode(r.code); setCartPickerTalle(''); setCartPickerQty('') }}
                            style={{width:28,height:28,borderRadius:6,border:'1.5px solid #E0E0DA',background:cartLines.some(l=>l.code===r.code)?'#f2cb12':'#F5F5F0',color:cartLines.some(l=>l.code===r.code)?'#121212':'#7a7a72',fontSize:16,lineHeight:1,cursor:'pointer',fontWeight:700,display:'flex',alignItems:'center',justifyContent:'center',padding:0}}>
                            +
                          </button>
                        </div>
                      : <div/>
                    }
                  </div>
                ))}
                {invRows.length === 0 && <div className="empty">{search ? `Sin resultados para «${search}».` : 'Sin artículos. Creá el primero con + Artículo.'}</div>}
              </div>
              {(filterShelf || filterUbic) && invRows.length > 0 && (() => {
                const totalPrendas = invRows.reduce((s, r) => s + (r.total || 0), 0)
                const ubicLabel = filterUbic || filterShelf
                return (
                  <div style={{marginTop:12,padding:'10px 16px',background:'#1a1a12',borderRadius:8,display:'flex',alignItems:'center',gap:12}}>
                    <span className="ubic-badge" style={{background:'#F2CB12',color:'#1a1a12',fontWeight:700,border:'none'}}>{ubicLabel}</span>
                    <span style={{color:'#F2CB12',fontWeight:700,fontSize:14}}>{invRows.length} referencia{invRows.length !== 1 ? 's' : ''}</span>
                    <span style={{color:'#8a8a72',fontSize:13}}>·</span>
                    <span style={{color:'#fff',fontWeight:700,fontSize:14}}>{totalPrendas} unidad{totalPrendas !== 1 ? 'es' : ''} en stock</span>
                  </div>
                )
              })()}
            </>
          )}

          {/* DETALLE */}
          {view === 'detalle' && detail && (
            <>
              <button className="back-link" onClick={() => setView('inventario')}>← Volver al inventario</button>
              <div className="detail-grid">
                <div className="card">
                  {/* Header global del artículo */}
                  <div style={{padding:'22px 24px',borderBottom:'1px solid #E7E7E3'}}>
                    <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:16}}>
                      <div style={{flex:1}}>
                        <div className="mono" style={{fontSize:12.5,color:'#8a8a82'}}>{detail.code}</div>
                        <div style={{fontWeight:800,fontSize:22,marginTop:3}}>{detail.name}</div>
                        {detail.detalle && <div style={{fontSize:13,color:'#5a5a52',marginTop:4}}>{detail.detalle}</div>}
                        <div style={{display:'flex',gap:8,marginTop:9,alignItems:'center',flexWrap:'wrap'}}>
                          <span className="badge gray">{detail.cat}</span>
                          {detail.low && <span className="badge low">Bajo mínimo</span>}
                        </div>
                      </div>
                      <div style={{textAlign:'right',flexShrink:0}}>
                        <div style={{fontFamily:'Oswald,sans-serif',fontSize:30,lineHeight:1}}>{detail.totalFmt}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82',marginTop:4}}>unidades totales</div>
                        {detail.precio > 0 && <div style={{marginTop:8,fontSize:13,fontWeight:700,color:'#1a1a1a'}}>$ {detail.precio.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</div>}
                        <button onClick={exportProductoExcel} style={{marginTop:10,padding:'5px 12px',borderRadius:6,border:'1px solid #2d6a4f',background:'#fff',color:'#2d6a4f',fontSize:12,fontWeight:700,cursor:'pointer'}}>↓ Excel</button>
                        {(currentUser?.role==='admin'||currentUser?.role==='admin-palacio') && <button onClick={() => openPrintWindow(buildReporteArticuloHtml(detail.code))} style={{marginTop:6,padding:'5px 12px',borderRadius:6,border:'1px solid #7a3800',background:'#fff',color:'#7a3800',fontSize:12,fontWeight:700,cursor:'pointer'}}>↓ PDF entregas</button>}
                      </div>
                    </div>
                  </div>

                  {/* Stock por ubicación */}
                  <div style={{padding:'18px 24px'}}>
                    {(() => {
                      const visibleEntries = detail.entries.filter(e => e.sizes.reduce((s, z) => s + z.qty, 0) > 0)
                      const ubicCounts = {}
                      visibleEntries.forEach(e => { ubicCounts[e.ubic] = (ubicCounts[e.ubic]||0) + 1 })
                      return visibleEntries.map((entry, idx) => {
                      const entryTot = entry.sizes.reduce((s, z) => s + z.qty, 0)
                      const hasDup = ubicCounts[entry.ubic] > 1
                      return (
                        <div key={entry.id}>
                          {idx > 0 && <div style={{borderTop:'1px solid #E7E7E3',margin:'20px 0'}} />}
                          <div style={{display:'flex',alignItems:'center',gap:10,marginBottom:14,flexWrap:'wrap'}}>
                            <span className="ubic-badge" style={{background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12',fontWeight:700}}>
                              <span style={{fontSize:11,color:'#9a7d00',fontFamily:'Archivo,sans-serif'}}>UBIC. </span>{entry.ubic}
                            </span>
                            <span style={{fontSize:12.5,color:'#8a8a82'}}>{fmt(entryTot)} u.</span>
                            {hasDup && !isSoloVista && idx === 0 && (
                              <button onClick={() => mergeEntriesByUbic(detail.code, entry.ubic)}
                                style={{marginLeft:'auto',padding:'4px 12px',borderRadius:6,border:'1px solid #C2473D',background:'#FBEAE8',color:'#C2473D',fontSize:12,fontWeight:700,cursor:'pointer'}}>
                                ⚠ Unificar registros duplicados
                              </button>
                            )}
                          </div>
                          <div style={{fontSize:12,color:'#8a8a82',fontWeight:700,letterSpacing:'.04em',marginBottom:14}}>STOCK POR TALLE</div>
                          {entry.sizes.map(s => (
                            <div key={s.talle} className="bar-row">
                              <div style={{width:46,fontWeight:700,fontSize:13.5}}>{s.talle}</div>
                              <div className="bar-track"><div className="bar-fill" style={{width:s.pct+'%',background:s.isLow||s.qty<=0?'#C2473D':'#f2cb12'}} /></div>
                              <div style={{textAlign:'right',flexShrink:0}}>
                                <div className="mono" style={{fontWeight:600,fontSize:13.5}}>{s.qty}</div>
                                <div style={{fontSize:10.5,color:'#8a8a82'}}>mín {s.min}</div>
                              </div>
                            </div>
                          ))}
                          {/* Botones por ubicación — solo para multi-entrada */}
                          {detail.entries.length > 1 && (
                            <div style={{display:'flex',gap:8,flexWrap:'wrap',marginTop:16}}>
                              {!isSoloVista && <button className="btn btn-green-light" onClick={() => { setSelectedId(entry.id); openReponer() }}>＋ Registrar entrada</button>}
                              {!isSoloVista && <button className="btn btn-gray-light" onClick={() => { setSelectedId(entry.id); openAjuste() }}>Ajustar stock</button>}
                              {!isSoloVista && <button className="btn btn-gray-dark" onClick={() => { setSelectedId(entry.id); openMover() }}>⇄ Cambiar de ubicación</button>}
                            </div>
                          )}
                        </div>
                      )
                    })})()}

                    {/* Acciones unificadas */}
                    <div className="detail-actions" style={{marginTop:20,paddingTop:20,borderTop:'1px solid #E7E7E3'}}>
                      {!isSoloVista && <button className="btn btn-yellow" onClick={openEntregaFromDetail}>Registrar entrega</button>}
                      {!isSoloVista && <button className="btn btn-black-yellow" onClick={() => { setCartPickerCode(selectedCode); setCartPickerTalle(''); setCartPickerQty('') }}>+ Entrega múltiple</button>}
                      {!isSoloVista && <button className="btn btn-ghost" onClick={openDevolucionFromDetail}>↩ Devolución</button>}
                      {detail.entries.length === 1 && !isSoloVista && <button className="btn btn-green-light" onClick={() => { setSelectedId(detail.entries[0].id); openReponer() }}>＋ Registrar entrada</button>}
                      {detail.entries.length === 1 && !isSoloVista && <button className="btn btn-gray-light" onClick={() => { setSelectedId(detail.entries[0].id); openAjuste() }}>Ajustar stock</button>}
                      {detail.entries.length === 1 && !isSoloVista && <button className="btn btn-gray-dark" onClick={() => { setSelectedId(detail.entries[0].id); openMover() }}>⇄ Cambiar de ubicación</button>}
                      {!isSoloVista && <button className="btn btn-ghost btn-full" onClick={() => { setSelectedId(detail.entries[0].id); openEdit() }}>✎ Editar artículo</button>}
                    </div>
                  </div>
                </div>
                <div className="card">
                  {detail.photos?.length > 0 && (
                    <div style={{padding:'16px 20px',borderBottom:'1px solid #F0F0EC'}}>
                      {detail.photos.length === 1
                        ? <div style={{display:'flex',justifyContent:'center'}}>
                            <img src={detail.photos[0]} alt={detail.name} style={{display:'block',maxWidth:'100%',maxHeight:400,borderRadius:8,border:'1px solid #E0E0DA',cursor:'pointer'}} onClick={()=>setPhotoPreview({photos:detail.photos,name:detail.name,idx:0})} />
                          </div>
                        : <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(120px,1fr))',gap:8}}>
                            {detail.photos.map((src,i) => (
                              <img key={i} src={src} alt={`${detail.name} ${i+1}`} onClick={()=>setPhotoPreview({photos:detail.photos,name:detail.name,idx:i})} style={{width:'100%',aspectRatio:'1',objectFit:'cover',borderRadius:8,border:'1px solid #E0E0DA',cursor:'pointer'}} />
                            ))}
                          </div>
                      }
                    </div>
                  )}
                  <div className="card-header"><div className="card-title">Movimientos</div></div>
                  {detail.noMovs && <div className="empty">Sin movimientos registrados.</div>}
                  {(movsExpanded ? detail.movs : detail.movs.slice(0,4)).map(m => (
                    <div key={m.id} style={{display:'flex',alignItems:'center',gap:12,padding:'13px 20px',borderBottom:'1px solid #F0F0EC'}}>
                      <span style={{width:9,height:9,borderRadius:'50%',flexShrink:0,background:m.tipo==='entrada'?'#2e9b5e':'#C2473D'}} />
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontWeight:600,fontSize:13}}>{m.detalle}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82'}}>{m.fecha} · Talle {m.talle}</div>
                      </div>
                      <div className="mono" style={{fontWeight:700,fontSize:14,color:m.tipo==='entrada'?'#2e9b5e':'#C2473D',flexShrink:0}}>
                        {m.tipo==='entrada'?'+':'−'}{m.qty}
                      </div>
                      {!isSoloVista && <button className="btn-del" onClick={() => m.delId ? askDeleteDelivery(m.delId) : askDeleteMov(m.id)}>✕</button>}
                    </div>
                  ))}
                  {detail.movs.length > 4 && (
                    <button onClick={() => setMovsExpanded(p=>!p)} style={{width:'100%',padding:'11px',border:'none',background:'none',cursor:'pointer',fontSize:12.5,color:'#8a8a82',fontWeight:600,borderTop:'1px solid #F0F0EC'}}>
                      {movsExpanded ? 'Ver menos ▲' : `Ver todos (${detail.movs.length}) ▼`}
                    </button>
                  )}
                </div>
              </div>
            </>
          )}

          {/* ENTREGAS */}
          {view === 'entregas' && (
            <>
              <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center',marginBottom:delFilterReceptor==='Deportes Anexos'?6:12}}>
                <div style={{display:'flex',gap:6,flexWrap:'wrap',flex:1}}>
                  <button className={`chip${delFilterReceptor===''?' active':''}`} onClick={() => { setDelFilterReceptor(''); setDelFilterDisciplina(''); setDelFilterPaga('') }}>Todos</button>
                  {deliveryReceptoresOrdenados.map(r => (
                    <button key={r} className={`chip${delFilterReceptor===r?' active':''}`} onClick={() => { setDelFilterReceptor(r); setDelFilterDisciplina(''); setDelFilterPaga('') }}>{r}</button>
                  ))}
                </div>
                {(currentUser?.role==='admin'||currentUser?.role==='admin-palacio') && <button className="btn btn-ghost" style={{fontSize:12,padding:'5px 11px',whiteSpace:'nowrap'}} onClick={exportEntregasPorArticuloExcel}>↓ Excel por artículo</button>}
                {(currentUser?.role==='admin'||currentUser?.role==='admin-palacio') && <button className="btn btn-ghost" style={{fontSize:12,padding:'5px 11px',whiteSpace:'nowrap'}} onClick={() => openPrintWindow(buildReporteArticuloHtml())}>↓ PDF por artículo</button>}
              </div>
              <div style={{marginBottom:12,position:'relative'}}>
                <input
                  className="field-input"
                  style={{paddingLeft:32,fontSize:13}}
                  placeholder="Buscar por prenda…"
                  value={delFilterPrenda}
                  onChange={e => setDelFilterPrenda(e.target.value)}
                />
                <span style={{position:'absolute',left:10,top:'50%',transform:'translateY(-50%)',fontSize:14,color:'#aaa',pointerEvents:'none'}}>🔍</span>
                {delFilterPrenda && <button onClick={() => setDelFilterPrenda('')} style={{position:'absolute',right:8,top:'50%',transform:'translateY(-50%)',background:'none',border:'none',cursor:'pointer',fontSize:14,color:'#aaa',padding:0}}>✕</button>}
              </div>
              {delFilterReceptor==='Deportes Anexos' && deportesAnexosDisciplinas.length > 0 && (
                <div style={{display:'flex',gap:6,flexWrap:'wrap',marginBottom:12}}>
                  <button className={`chip${delFilterDisciplina===''?' active':''}`} onClick={() => setDelFilterDisciplina('')}>Todas</button>
                  {deportesAnexosDisciplinas.map(d => (
                    <button key={d} className={`chip${delFilterDisciplina===d?' active':''}`} onClick={() => setDelFilterDisciplina(d)}>{d}</button>
                  ))}
                </div>
              )}
              {delFilterReceptor==='Protocolo' && currentUser?.role !== 'admin-palacio' && (() => {
                const totalRec = deliveryRows.filter(d => d.receptor==='Protocolo' && d.paga==='si' && (!delFilterPersona || normStr(d.persona).includes(normStr(delFilterPersona)))).reduce((s,d) => s+(d.monto||0), 0)
                return (
                  <div style={{display:'flex',gap:6,flexWrap:'wrap',alignItems:'center',marginBottom:12}}>
                    <span style={{fontSize:12,color:'#8a8a82',fontWeight:600}}>Paga:</span>
                    <button className={`chip${delFilterPaga===''?' active':''}`} onClick={() => setDelFilterPaga('')}>Todos</button>
                    <button className={`chip${delFilterPaga==='si'?' active':''}`} onClick={() => setDelFilterPaga('si')}>SÍ</button>
                    <button className={`chip${delFilterPaga==='no'?' active':''}`} onClick={() => setDelFilterPaga('no')}>NO</button>
                    {totalRec > 0 && <span style={{marginLeft:'auto',fontSize:12,fontWeight:700,color:'#2e9b5e'}}>Recaudado: $ {totalRec.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>}
                  </div>
                )
              })()}
            {delFilterPersona && delFilterReceptor !== REP_FILTER && filteredDeliveryRows.length > 0 && (() => {
              const totalPrendas = filteredDeliveryRows.reduce((s,d) => s+d.totalUd, 0)
              const artMap = {}
              filteredDeliveryRows.forEach(d => (d.lines||[]).forEach(l => {
                const key = (codeName[l.code]||l.code) + (l.talle ? ' ' + l.talle : '')
                artMap[key] = (artMap[key]||0) + l.qty
              }))
              const artList = Object.entries(artMap).sort((a,b) => b[1]-a[1])
              return (
                <div style={{background:'#F5F5F0',border:'1px solid #E0E0DA',borderRadius:10,padding:'14px 18px',marginBottom:8}}>
                  <div style={{display:'flex',alignItems:'center',gap:12,marginBottom:artList.length?12:0,flexWrap:'wrap'}}>
                    <div style={{fontWeight:700,fontSize:14}}>{filteredDeliveryRows[0].persona}</div>
                    <div style={{background:'#121212',color:'#f2cb12',borderRadius:6,padding:'3px 10px',fontWeight:700,fontSize:13,fontFamily:'IBM Plex Mono,monospace',whiteSpace:'nowrap'}}>
                      {totalPrendas} prenda{totalPrendas!==1?'s':''} entregada{totalPrendas!==1?'s':''}
                    </div>
                    <div style={{fontSize:12,color:'#8a8a82'}}>{filteredDeliveryRows.length} entrega{filteredDeliveryRows.length!==1?'s':''}</div>
                  </div>
                  {artList.length > 0 && (
                    <div style={{display:'flex',flexWrap:'wrap',gap:'6px 10px'}}>
                      {artList.map(([art, qty]) => (
                        <span key={art} style={{fontSize:12,background:'#fff',border:'1px solid #E0E0DA',borderRadius:5,padding:'3px 9px',color:'#3a3a32'}}>
                          <span style={{fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:'#121212',marginRight:5}}>×{qty}</span>{art}
                        </span>
                      ))}
                    </div>
                  )}
                </div>
              )
            })()}
            <div className="card table-wrap">
              <div className="card-header">
                <div className="card-title">{delFilterReceptor===REP_FILTER ? 'Reposiciones 1° División' : 'Historial de entregas'}</div>
                <div className="card-spacer"/>
                <span style={{fontSize:12.5,color:'#8a8a82'}}>
                  {delFilterReceptor===REP_FILTER
                    ? `${filteredRepRows.length} de ${(db.reposiciones||[]).length} reposiciones`
                    : `${filteredDeliveryRows.length} de ${kpis.entregas} entregas`}
                </span>
                {delFilterReceptor!==REP_FILTER && (
                  remitoSelIds !== null
                    ? <button onClick={() => setRemitoSelIds(null)} style={{marginLeft:10,padding:'5px 12px',borderRadius:6,border:'1px solid #ccc',background:'#f5f5f0',color:'#666',fontSize:12,fontWeight:600,cursor:'pointer'}}>Cancelar</button>
                    : <button className="btn btn-ghost" style={{border:'1px solid #7a5800',color:'#7a5800'}} onClick={() => setRemitoSelIds(new Set())}>↓ Remito</button>
                )}
              </div>
              <div className={`table-header ${delFilterReceptor==='Deportes Anexos'?'del-cols-disc':'del-cols'}`}>
                <div>FECHA</div><div>INTEGRANTE / GRUPO</div>
                {delFilterReceptor==='Deportes Anexos' && <div>DISCIPLINA</div>}
                <div className="del-col-detail">DETALLE</div>
                <div style={{textAlign:'center'}}>TOTAL</div>
                <div className="del-col-por">USUARIO</div>
                <div style={{textAlign:'right'}}>ESTADO</div><div/>
              </div>
              {delFilterReceptor===REP_FILTER
                ? filteredRepRows.map(d => (
                    <div key={d.id} className="table-row del-cols clickable" onClick={() => setRepDetail(d._rep)}>
                      <div className="mono" style={{fontSize:12.5,color:'#6a6a62'}}>{d.fecha}</div>
                      <div style={{display:'flex',alignItems:'center',gap:11,minWidth:0}}>
                        <div className="avatar lg">{d.ini}</div>
                        <div style={{minWidth:0}}>
                          <div style={{fontWeight:600,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.persona}</div>
                          {d.subLabel && <div style={{fontSize:11.5,color:'#8a8a82'}}>{d.subLabel}</div>}
                        </div>
                      </div>
                      <div className="del-col-detail" style={{color:'#6a6a62',fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.resumen}</div>
                      <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace'}}>{d.totalUd}</div>
                      <div className="del-col-por" style={{fontSize:12.5,color:'#8a8a82',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.creadoPor || '—'}</div>
                      <div/><div/>
                    </div>
                  ))
                : filteredDeliveryRows.map(d => {
                    const isSelected = remitoSelIds?.has(d.id)
                    const handleClick = () => {
                      if (remitoSelIds !== null) {
                        setRemitoSelIds(prev => {
                          const next = new Set(prev)
                          next.has(d.id) ? next.delete(d.id) : next.add(d.id)
                          return next
                        })
                      } else {
                        setSelectedDeliveryId(d.id)
                      }
                    }
                    return (
                    <div key={d.id} className={`table-row ${delFilterReceptor==='Deportes Anexos'?'del-cols-disc':'del-cols'} clickable`}
                      onClick={handleClick}
                      style={isSelected ? {background:'#FFFBEA',outline:'2px solid #f2cb12',outlineOffset:'-2px'} : {}}>
                      {remitoSelIds !== null
                        ? <div style={{display:'flex',alignItems:'center',justifyContent:'center'}}>
                            <div style={{width:18,height:18,borderRadius:4,border:'2px solid',borderColor:isSelected?'#7a5800':'#ccc',background:isSelected?'#f2cb12':'#fff',display:'flex',alignItems:'center',justifyContent:'center',fontSize:12,fontWeight:700,color:'#7a5800',flexShrink:0}}>
                              {isSelected ? '✓' : ''}
                            </div>
                          </div>
                        : <div className="mono" style={{fontSize:12.5,color:'#6a6a62'}}>{d.fecha}</div>
                      }
                      <div style={{display:'flex',alignItems:'center',gap:11,minWidth:0}}>
                        {remitoSelIds !== null && <div className="mono" style={{fontSize:11,color:'#8a8a82',whiteSpace:'nowrap'}}>{d.fecha}</div>}
                        <div className="avatar lg">{d.ini}</div>
                        <div style={{minWidth:0}}>
                          <div style={{fontWeight:600,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.persona}</div>
                          <div style={{fontSize:11.5,color:'#8a8a82'}}>
                            {d.receptor}
                            {d.paga !== null && d.paga !== undefined && currentUser?.role !== 'admin-palacio' && <span style={{marginLeft:6,fontWeight:600,color:d.paga==='si'?'#2e9b5e':d.paga==='descuento'?'#8a5a00':'#C2473D'}}>· Paga: {d.paga==='si'?'Sí':d.paga==='descuento'?'Desc. salario':'No'}{d.paga==='si'&&d.monto>0?' — $ '+d.monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2}):''}</span>}
                          </div>
                        </div>
                      </div>
                      {delFilterReceptor==='Deportes Anexos' && <div style={{fontSize:12.5,color:'#1a1a1a',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.disciplina||<span style={{color:'#ccc'}}>—</span>}</div>}
                      <div className="del-col-detail" style={{color:'#6a6a62',fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.resumen}</div>
                      <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace'}}>{d.totalUd}</div>
                      <div className="del-col-por" style={{fontSize:12.5,color:'#8a8a82',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{d.creadoPor || '—'}</div>
                      <div style={{textAlign:'right'}}>
                        {(() => { const st=d.status||'aceptado'; const bSt={borderRadius:5,padding:'2px 7px',fontSize:11,fontWeight:700,whiteSpace:'nowrap'}; return st==='pendiente'?<span style={{...bSt,background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}}>Pendiente</span>:st==='rechazado'?<span style={{...bSt,background:'#FBEAE8',color:'#C2473D',border:'1px solid #C2473D'}}>Rechazado</span>:st==='pendiente_separar'?<span style={{...bSt,background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B'}}>Pend. separar</span>:<span style={{...bSt,background:'#EDF7F2',color:'#2e9b5e',border:'1px solid #2e9b5e'}}>Aceptado</span> })()}
                      </div>
                      <div style={{display:'flex',justifyContent:'flex-end',alignItems:'center',gap:6}}>
                        {isAdmin && (d.status||'aceptado') === 'pendiente' && remitoSelIds === null && (
                          <button style={{padding:'2px 8px',borderRadius:5,border:'none',cursor:'pointer',fontWeight:700,fontSize:11,background:'#2e9b5e',color:'#fff',whiteSpace:'nowrap'}}
                            onClick={e => { e.stopPropagation(); adminAceptar(d.id) }}>✓ Aceptar</button>
                        )}
                        {!isSoloVista && remitoSelIds === null && <button className="btn-del" onClick={e => { e.stopPropagation(); askDeleteDelivery(d.id) }}>✕</button>}
                      </div>
                    </div>
                    )
                  })
              }
              {(delFilterReceptor===REP_FILTER ? filteredRepRows : filteredDeliveryRows).length === 0 && <div className="empty">{delFilterReceptor===REP_FILTER ? 'No hay reposiciones registradas.' : delFilterReceptor||delFilterPersona ? 'Sin entregas para este filtro.' : 'Sin entregas registradas.'}</div>}
              {remitoSelIds !== null && remitoSelIds.size > 0 && (
                <div style={{position:'sticky',bottom:0,background:'#121212',padding:'12px 20px',display:'flex',alignItems:'center',gap:12,borderTop:'2px solid #f2cb12'}}>
                  <span style={{color:'#f2cb12',fontWeight:700,fontSize:13,flex:1}}>{remitoSelIds.size} entrega{remitoSelIds.size!==1?'s':''} seleccionada{remitoSelIds.size!==1?'s':''}</span>
                  <button onClick={() => {
                    const sel = filteredDeliveryRows.filter(d => remitoSelIds.has(d.id))
                    openPrintWindow(buildRemitoCombinadoHtml(sel))
                    setRemitoSelIds(null)
                  }} style={{background:'#f2cb12',color:'#121212',border:'none',padding:'8px 20px',borderRadius:6,fontWeight:700,fontSize:13,cursor:'pointer'}}>
                    Generar remito
                  </button>
                  <button onClick={() => setRemitoSelIds(null)} style={{background:'none',border:'1px solid #555',color:'#aaa',padding:'8px 14px',borderRadius:6,fontSize:12,cursor:'pointer'}}>Cancelar</button>
                </div>
              )}
            </div>
            </>
          )}

          {/* MOVIMIENTOS */}
          {view === 'movimientos' && (
            <>
              <div className="chips">
                {movChipDefs.map(([label]) => (
                  <button key={label} className={`chip${movFilter===label?' active':''}`} onClick={() => setMovFilter(label)}>{label}</button>
                ))}
              </div>
              <div className="card table-wrap">
                <div className="table-header mov-cols">
                  <div>FECHA</div><div>ARTÍCULO / DETALLE</div>
                  <div className="mov-col-tipo">TIPO</div>
                  <div className="mov-col-talle">TALLE</div>
                  <div className="mov-col-por">USUARIO</div>
                  <div style={{textAlign:'right'}}>CANT.</div><div/>
                </div>
                {movRows.map(m => {
                  const kind = movKind(m)
                  const kindLabel = {entrega:'Entrega',devolucion:'Devolución',ajuste:'Ajuste',ingreso:'Ingreso'}[kind]
                  const kindClass = {entrega:'exit',devolucion:'entry',ajuste:'yellow',ingreso:'entry'}[kind]
                  return (
                    <div key={m.id} className="table-row mov-cols">
                      <div className="mono" style={{fontSize:12.5,color:'#6a6a62'}}>{m.fecha}</div>
                      <div style={{minWidth:0}}>
                        <div style={{fontWeight:600,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{m.name||codeName[m.code]||m.code}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{m.detalle}</div>
                      </div>
                      <div className="mov-col-tipo"><span className={`badge ${kindClass}`}>{kindLabel}</span></div>
                      <div className="mov-col-talle" style={{color:'#6a6a62'}}>{m.talle}</div>
                      <div className="mov-col-por" style={{fontSize:12.5,color:'#8a8a82',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{m.creadoPor || '—'}</div>
                      <div style={{textAlign:'right'}}>
                        <span className="mono" style={{fontWeight:700,fontSize:14,color:m.tipo==='entrada'?'#2e9b5e':'#C2473D'}}>
                          {m.tipo==='entrada'?'+':'−'}{m.qty}
                        </span>
                      </div>
                      <div style={{display:'flex',justifyContent:'flex-end'}}>
                        {!isSoloVista && <button className="btn-del" style={{width:28,height:28}} onClick={() => m.delId ? askDeleteDelivery(m.delId) : askDeleteMov(m.id)}>✕</button>}
                      </div>
                    </div>
                  )
                })}
                {movRows.length === 0 && <div className="empty">Sin movimientos para este filtro.</div>}
              </div>
            </>
          )}

          {/* RECEPTORES */}
          {view === 'usuarios-reg' && (
            <div style={{display:'flex',flexDirection:'column',gap:10,padding:'0 2px'}}>
              {[...db.users].sort((a,b) => (a.role==='admin'?0:1)-(b.role==='admin'?0:1)).map(u => (
                <div key={u.username} className="card" style={{padding:'16px 20px',display:'flex',alignItems:'center',gap:14,borderLeft: u.status==='pendiente' ? '3px solid #f2cb12' : undefined}}>
                  <div className="avatar" style={{flexShrink:0,width:42,height:42,fontSize:15,opacity:u.status==='pendiente'?.6:1}}>{ini(u.displayName||u.username)}</div>
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{fontWeight:700,fontSize:14,display:'flex',alignItems:'center',gap:8}}>
                      {u.displayName||u.username}
                      {u.status==='pendiente' && <span style={{background:'#FFF8DC',color:'#8a6200',border:'1px solid #e6be00',borderRadius:4,padding:'1px 7px',fontSize:10,fontWeight:700}}>PENDIENTE</span>}
                    </div>
                    <div style={{fontSize:12,color:'#8a8a82',marginTop:2}}>{u.email||u.username}</div>
                    {(u.cargo||u.categoria||u.division) && (
                      <div style={{fontSize:12,color:'#8a8a82',marginTop:2,display:'flex',flexWrap:'wrap',gap:4,alignItems:'center'}}>
                        {u.cargo && <span>{u.cargo}</span>}
                        {u.categoria && <span style={{background:'#F0F0EC',borderRadius:4,padding:'1px 6px',fontSize:11}}>{u.categoria}</span>}
                        {u.division && <span style={{background:'#E8F0FE',borderRadius:4,padding:'1px 6px',fontSize:11,color:'#1a56db'}}>{u.division}</span>}
                      </div>
                    )}
                    {u.telefono && <div style={{fontSize:12,color:'#8a8a82',marginTop:2}}>{u.telefono}</div>}
                    {u.status==='pendiente' && currentUser?.role==='admin' && (
                      <div style={{display:'flex',gap:8,marginTop:10}}>
                        <button onClick={()=>approveUser(u.username)} style={{padding:'5px 14px',borderRadius:5,border:'none',cursor:'pointer',fontWeight:700,fontSize:12,background:'#f2cb12',color:'#121212'}}>Aprobar</button>
                        <button onClick={()=>rejectUser(u.username)} style={{padding:'5px 14px',borderRadius:5,border:'1px solid #C2473D',cursor:'pointer',fontWeight:700,fontSize:12,background:'none',color:'#C2473D'}}>Rechazar</button>
                      </div>
                    )}
                  </div>
                  <span style={{background:u.role==='admin'?'#121212':u.role==='solo-vista'?'#FFF4E6':'#EDF7F2',color:u.role==='admin'?'#f2cb12':u.role==='solo-vista'?'#c2560a':'#2e9b5e',border:'1px solid '+(u.role==='admin'?'#3a3a3a':u.role==='solo-vista'?'#e8834a':'#2e9b5e'),borderRadius:5,padding:'2px 8px',fontSize:11,fontWeight:700,flexShrink:0}}>
                    {ROLE_LABELS[u.role]||'Receptor'}
                  </span>
                </div>
              ))}
            </div>
          )}

          {view === 'receptores' && (
            <div className="receptor-grid">
              {receptorCards.map(r => (
                <div key={r.name} className="card" style={{padding:20,display:'flex',gap:14,alignItems:'center',cursor:'pointer'}} onClick={() => setSelectedReceptor(r.name)}>
                  <div className="avatar xl">{r.ini}</div>
                  <div style={{flex:1}}>
                    <div style={{fontWeight:700,fontSize:15}}>{r.name}</div>
                    <div style={{fontSize:12.5,color:'#8a8a82',marginTop:3}}>{r.count} entregas · {r.unidades} unidades</div>
                  </div>
                  <span style={{color:'#C8C8C0',fontSize:20}}>›</span>
                </div>
              ))}
              <div className="card" style={{padding:20,display:'flex',gap:14,alignItems:'center',cursor:'pointer'}} onClick={() => setView('reposiciones')}>
                <div className="avatar xl" style={{background:'#f2cb12',color:'#121212'}}>R</div>
                <div style={{flex:1}}>
                  <div style={{fontWeight:700,fontSize:15}}>Reposiciones Primera División</div>
                  <div style={{fontSize:12.5,color:'#8a8a82',marginTop:3}}>{(db.reposiciones||[]).length} reposiciones registradas</div>
                </div>
                <span style={{color:'#C8C8C0',fontSize:20}}>›</span>
              </div>
            </div>
          )}
          {/* CAMISETAS UTILERÍA */}
          {view === 'utileria' && (
            <div style={{display:'flex',flexDirection:'column',gap:10}}>
              <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:180}}>
                <div className="kpi-label">CAMISETAS REGISTRADAS</div>
                <div className="kpi-value">{(db.camisetasUtileria||[]).reduce((s,c)=>s+(Number(c.cantidad)||1),0)}</div>
                <div className="kpi-sub">en utilería</div>
              </div>
              {(() => {
                const activeFiltros = [utiFilter,utiFilterJugador,utiFilterTipo,utiFilterTemp,utiFilterModelo,utiFilterUbic].filter(Boolean).length
                const ubicsUsadas = [...new Set((db.camisetasUtileria||[]).map(c => c.ubic).filter(Boolean))].sort()
                const clearAll = () => { setUtiFilter(''); setUtiFilterJugador(''); setUtiFilterTipo(''); setUtiFilterTemp(''); setUtiFilterModelo(''); setUtiFilterUbic('') }
                const modelosOrden = [...new Set([...MODELOS_JUGADOR,...MODELOS_GOLERO])]
                const modelosDisponibles = modelosOrden.filter(m => (db.camisetasUtileria||[]).some(c => c.modelo === m && (!utiFilterTipo || c.tipo === utiFilterTipo)))
                const temporadasOrden = ['2012/2013','2013/2014','2014/2015','2015/2016','2016','2017','2018','2019','2020','2021','2022','2023','2024','2025','2026']
                const temporadasDisponibles = temporadasOrden.filter(t => (db.camisetasUtileria||[]).some(c => c.temporada === t && (!utiFilterTipo || c.tipo === utiFilterTipo)))
                return (
                  <div style={{display:'flex',gap:8,alignItems:'flex-start',justifyContent:'space-between'}}>
                    <div style={{flex:1}}>
                      {/* Barra colapsable */}
                      <div style={{display:'flex',gap:8,alignItems:'center',marginBottom: utiFiltersOpen ? 10 : 0}}>
                        <button onClick={()=>setUtiFiltersOpen(p=>!p)}
                          style={{display:'flex',alignItems:'center',gap:6,padding:'6px 12px',borderRadius:7,border:'1px solid #D0D0CA',background: utiFiltersOpen?'#121212':'#F5F5F0',color: utiFiltersOpen?'#f2cb12':'#5a5a52',fontWeight:600,fontSize:12.5,cursor:'pointer'}}>
                          <span style={{fontSize:13}}>{utiFiltersOpen ? '▲' : '▼'}</span>
                          Filtros
                          {activeFiltros > 0 && <span style={{background:'#f2cb12',color:'#121212',borderRadius:10,padding:'1px 7px',fontSize:11,fontWeight:800,marginLeft:2}}>{activeFiltros}</span>}
                        </button>
                        {activeFiltros > 0 && (
                          <>
                            {utiFilter && <span style={{fontSize:12,background:'#121212',color:'#f2cb12',borderRadius:5,padding:'2px 8px',fontWeight:600}}>{utiFilter}</span>}
                            {utiFilterTipo && <span style={{fontSize:12,background:'#121212',color:'#f2cb12',borderRadius:5,padding:'2px 8px',fontWeight:600}}>{utiFilterTipo}</span>}
                            {utiFilterTemp && <span style={{fontSize:12,background:'#121212',color:'#f2cb12',borderRadius:5,padding:'2px 8px',fontWeight:600}}>{utiFilterTemp}</span>}
                            {utiFilterModelo && <span style={{fontSize:12,background:'#121212',color:'#f2cb12',borderRadius:5,padding:'2px 8px',fontWeight:600}}>{utiFilterModelo}</span>}
                            {utiFilterUbic && <span style={{fontSize:12,background:'#121212',color:'#f2cb12',borderRadius:5,padding:'2px 8px',fontWeight:600,fontFamily:'IBM Plex Mono,monospace'}}>{utiFilterUbic}</span>}
                            <button onClick={clearAll} style={{fontSize:12,color:'#C2473D',background:'none',border:'none',cursor:'pointer',fontWeight:600,padding:'2px 4px'}}>Limpiar</button>
                          </>
                        )}
                      </div>
                      {/* Panel de filtros */}
                      {utiFiltersOpen && (
                        <div style={{display:'flex',flexDirection:'column',gap:6,background:'#F5F5F0',border:'1px solid #E0E0DA',borderRadius:8,padding:'12px 14px'}}>
                          <div style={{display:'flex',gap:5,flexWrap:'wrap',alignItems:'center'}}>
                            <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',minWidth:82}}>COMPETICIÓN</span>
                            <button className={`chip${utiFilter===''?' active':''}`} onClick={()=>setUtiFilter('')}>Todas</button>
                            {COMPETICIONES.map(c => <button key={c} className={`chip${utiFilter===c?' active':''}`} onClick={()=>setUtiFilter(c)}>{c}</button>)}
                          </div>
                          <div style={{display:'flex',gap:5,flexWrap:'wrap',alignItems:'center'}}>
                            <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',minWidth:82}}>TIPO</span>
                            <button className={`chip${utiFilterTipo===''?' active':''}`} onClick={()=>setUtiFilterTipo('')}>Todos</button>
                            {['JUGADOR','GOLERO'].map(t => <button key={t} className={`chip${utiFilterTipo===t?' active':''}`} onClick={()=>{
                              setUtiFilterTipo(t)
                              const disponiblesNuevo = modelosOrden.filter(m => (db.camisetasUtileria||[]).some(c => c.modelo === m && c.tipo === t))
                              if (utiFilterModelo && !disponiblesNuevo.includes(utiFilterModelo)) setUtiFilterModelo('')
                              const tempsNuevo = temporadasOrden.filter(tm => (db.camisetasUtileria||[]).some(c => c.temporada === tm && c.tipo === t))
                              if (utiFilterTemp && !tempsNuevo.includes(utiFilterTemp)) setUtiFilterTemp('')
                            }}>{t}</button>)}
                          </div>
                          <div style={{display:'flex',gap:5,flexWrap:'wrap',alignItems:'center'}}>
                            <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',minWidth:82}}>TEMPORADA</span>
                            <button className={`chip${utiFilterTemp===''?' active':''}`} onClick={()=>setUtiFilterTemp('')}>Todas</button>
                            {temporadasDisponibles.map(t => <button key={t} className={`chip${utiFilterTemp===t?' active':''}`} onClick={()=>setUtiFilterTemp(t)}>{t}</button>)}
                          </div>
                          <div style={{display:'flex',gap:5,flexWrap:'wrap',alignItems:'center'}}>
                            <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',minWidth:82}}>MODELO</span>
                            <button className={`chip${utiFilterModelo===''?' active':''}`} onClick={()=>setUtiFilterModelo('')}>Todos</button>
                            {modelosDisponibles.map(m => <button key={m} className={`chip${utiFilterModelo===m?' active':''}`} onClick={()=>setUtiFilterModelo(m)}>{m}</button>)}
                          </div>
                          {ubicsUsadas.length > 0 && (
                            <div style={{display:'flex',gap:5,flexWrap:'wrap',alignItems:'center'}}>
                              <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',minWidth:82}}>UBICACIÓN</span>
                              <button className={`chip${utiFilterUbic===''?' active':''}`} onClick={()=>setUtiFilterUbic('')}>Todas</button>
                              {ubicsUsadas.map(u => <button key={u} className={`chip${utiFilterUbic===u?' active':''}`} onClick={()=>setUtiFilterUbic(u)} style={{fontFamily:'IBM Plex Mono,monospace'}}>{u}</button>)}
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                    {!isSoloVista && <button className="btn btn-dark" style={{flexShrink:0}} onClick={()=>{ setUtiForm({tipo:'',competicion:COMPETICIONES[0],numero:'',jugador:'',talle:'S',modelo:'',estampado:'',parches:'',detalle:'',temporada:'',cantidad:1,utiEstante:'1',utiAltura:'A',photos:[],id:null}); setUtiModal(true) }}>+ Camiseta</button>}
                  </div>
                )
              })()}
              <div className="card" style={{overflow:'auto'}}>
                <div style={{display:'grid',gridTemplateColumns:'44px 74px 62px 90px 46px 44px 1fr 110px 1fr 1fr 32px 50px 60px 65px 28px 18px',background:'#121212',padding:'9px 16px',gap:8,minWidth:1080}}>
                  {['','TEMP.','USO','MODELO','NRO.','TALLE','JUGADOR','ESTAMPADO','COMPETICIÓN','PARCHES','OBS.','CANT.','UBIC.','','',''].map((h,i) => (
                    <div key={i} style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:.5,textAlign:[5,7,9,10,11,12].includes(i)?'center':'left'}}>{h}</div>
                  ))}
                </div>
                {utiFiltered.length === 0
                  ? <div style={{padding:28,textAlign:'center',color:'#8a8a82',fontSize:13}}>No hay camisetas que coincidan con los filtros.</div>
                  : utiFiltered.map(c => (
                      <div key={c.id} onClick={()=>setUtiDetalle(c)} style={{display:'grid',gridTemplateColumns:'44px 74px 62px 90px 46px 44px 1fr 110px 1fr 1fr 32px 50px 60px 65px 28px 18px',padding:'10px 16px',borderBottom:'1px solid #F0F0EC',alignItems:'center',gap:8,minWidth:1080,cursor:'pointer'}}
                        onMouseEnter={e=>e.currentTarget.style.background='#FAFAF6'} onMouseLeave={e=>e.currentTarget.style.background=''}>
                        <div>{(c.photos||[]).length > 0
                          ? <img src={c.photos[0]} alt="foto" style={{width:36,height:36,objectFit:'cover',borderRadius:6,border:'1px solid #E0E0DA',display:'block',cursor:'pointer'}} onClick={e=>{e.stopPropagation(); setPhotoPreview({photos:c.photos,idx:0})}} />
                          : <div style={{width:36,height:36,borderRadius:6,border:'1px dashed #D0D0CA',background:'#F5F5F0',display:'flex',alignItems:'center',justifyContent:'center',fontSize:14,color:'#C0C0BA'}}>📷</div>
                        }</div>
                        <div style={{fontSize:12,color:'#1a1a1a',whiteSpace:'nowrap'}}>{c.temporada||<span style={{color:'#ccc'}}>—</span>}</div>
                        <div>{c.tipo && <span style={{fontSize:10,fontWeight:700,background:c.tipo==='GOLERO'?'#EDF7F2':'#F0F0EC',color:c.tipo==='GOLERO'?'#2e9b5e':'#5a5a52',border:'1px solid '+(c.tipo==='GOLERO'?'#2e9b5e':'#D0D0CA'),borderRadius:4,padding:'2px 5px'}}>{c.tipo}</span>}</div>
                        <div style={{fontSize:12,fontWeight:600,color:'#1a1a1a',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{c.modelo||<span style={{color:'#ccc'}}>—</span>}</div>
                        <div style={{fontWeight:800,fontSize:17,fontFamily:'IBM Plex Mono,monospace',color:'#1a1a1a'}}>{c.numero}</div>
                        <div style={{fontSize:13,fontWeight:700,textAlign:'center',color:'#1a1a1a'}}>{c.talle}</div>
                        <div style={{fontWeight:600,fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',color:'#1a1a1a'}}>
                          {c.jugador || <span style={{color:'#aaa',fontStyle:'italic',fontWeight:400}}>Sin asignar</span>}
                        </div>
                        <div style={{fontSize:12,color:'#1a1a1a',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',textAlign:'center'}}>{c.estampado||<span style={{color:'#ccc'}}>—</span>}</div>
                        <div style={{fontSize:12,color:'#1a1a1a',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{c.competicion||<span style={{color:'#ccc'}}>—</span>}</div>
                        <div style={{fontSize:12,color:'#1a1a1a',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',textAlign:'center'}}>{c.parches||<span style={{color:'#ccc'}}>—</span>}</div>
                        <div style={{textAlign:'center'}}>{c.detalle ? <span title={c.detalle} onClick={e=>e.stopPropagation()} style={{fontSize:15,color:'#8a8a82',cursor:'help'}}>ℹ</span> : null}</div>
                        <div style={{fontSize:13,fontWeight:700,textAlign:'center',color:'#1a1a1a'}}>{c.cantidad ?? 1}</div>
                        <div style={{fontSize:11,fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:c.ubic?'#1a1a1a':'#ccc',textAlign:'center'}}>{c.ubic||'—'}</div>
                        {!isSoloVista && <button className="btn btn-ghost" style={{padding:'4px 10px',fontSize:12}} onClick={e=>{
                          e.stopPropagation()
                          const ubicMatch = (c.ubic||'').match(/^(\d+)([A-E])$/)
                          setUtiForm({...c, photos:c.photos||[], utiEstante:ubicMatch?ubicMatch[1]:'1', utiAltura:ubicMatch?ubicMatch[2]:'A'})
                          setUtiModal(true)
                        }}>Editar</button>}
                        {!isSoloVista && <button onClick={e=>{ e.stopPropagation(); if(window.confirm('¿Desea eliminar esta camiseta?')) deleteUti(c.id) }} style={{background:'none',border:'none',cursor:'pointer',fontSize:18,color:'#C2473D',padding:'0 4px',lineHeight:1}}>×</button>}
                        <span style={{color:'#C8C8C0',fontSize:16}}>›</span>
                      </div>
                    ))
                }
              </div>
            </div>
          )}

          {/* CONTRATO PUMA */}
          {view === 'contrato-puma' && (() => {
            const TOTAL_CONTRATO = 17200
            const RECEPTOR_ORDER = ['Protocolo','1° División','Equipos de juego 1° División','3 División','Juveniles','Femenino','Juveniles Femenino','Basket','Captación','Futbol Sala Masculino','Futbol Sala Femenino','Funcionarios']
            const RECEPTOR_COLORS = {
              'Protocolo':             '#7BC67E',
              '1° División':           '#f2cb12',
              '3° División':           '#BDBDBD',
              'Juveniles':             '#5a5a5a',
              'Femenino':              '#9B59B6',
              'Juveniles Femenino':    '#C2185B',
              'Basket':                '#FF7043',
              'Captación':             '#4FC3F7',
              'Fútbol Sala Masculino': '#1565C0',
              'Fútbol Sala Femenino':  '#F48FB1',
              'Deportes Anexos':       '#E53935',
              'Funcionarios':          '#90A4AE',
              'Marketing':             '#26A69A',
              'Sponsors':              '#8D6E63',
              'Canjes':                '#78909C',
              'Equipos de juego 1° División': '#FFD600',
            }
            const repUnidades = (db.reposiciones||[]).reduce((s, r) =>
              s + (r.jugadores||[]).reduce((a, j) => a + (Number(j.cantCamiseta)||0) + (Number(j.cantShort)||0), 0), 0)
            const extrasUnidades = (db.descExtras||[]).reduce((s,e) => s + (e.cantidad||1), 0)
            const extrasMonto    = (db.descExtras||[]).reduce((s,e) => s + e.precio*(e.cantidad||1), 0)
            const pumaDeliveries = (db.deliveries||[]).filter(d => !d.excludePuma && d.status !== 'pendiente_separar')
            const getNetQty = (d, l, li) => {
              const devs = (d.devoluciones||[]).filter(dv => dv.lineIdx === li && dv.talle === l.talle)
              const devTotal = devs.reduce((s, dv) => s + (dv.qty||0), 0)
              return Math.max(0, l.qty - devTotal)
            }
            const repCamisetasU = pumaDeliveries.filter(d => d.receptor === 'Reposición Camisetas').reduce((s,d)=>s+d.lines.reduce((x,l,li)=>x+getNetQty(d,l,li),0),0)
            const baseData = RECEPTORES.filter(n => n !== 'Reposición Camisetas').map(name => {
                const ds = pumaDeliveries.filter(d => d.receptor === name)
                const extraU = name === 'Protocolo' ? extrasUnidades : 0
                const extraM = name === 'Protocolo' ? extrasMonto : 0
                const unidades = ds.reduce((s,d)=>s+d.lines.reduce((x,l,li)=>x+getNetQty(d,l,li),0),0) + extraU
                const monto = ds.reduce((s,d)=>s+d.lines.reduce((x,l,li)=>{const art=articles.find(a=>a.code===l.code);return x+(art?.precio||0)*getNetQty(d,l,li)},0),0) + extraM
                return { name, unidades, pct: unidades / TOTAL_CONTRATO * 100, monto }
              })
            const equiposTotal = repUnidades + repCamisetasU
            baseData.push({ name: 'Equipos de juego 1° División', unidades: equiposTotal, pct: equiposTotal / TOTAL_CONTRATO * 100, monto: 0 })
            const data = baseData.sort((a, b) => {
                const ia = RECEPTOR_ORDER.indexOf(a.name)
                const ib = RECEPTOR_ORDER.indexOf(b.name)
                if (ia === -1 && ib === -1) return 0
                if (ia === -1) return 1
                if (ib === -1) return -1
                return ia - ib
              })
            const totalUsado = data.reduce((s, r) => s + r.unidades, 0)
            const pctTotal = totalUsado / TOTAL_CONTRATO * 100
            const maxPct = Math.max(...data.map(r => r.pct), 1)
            const BAR_HEIGHT = 220
            return (
              <div style={{display:'flex',flexDirection:'column',gap:20}}>
                {/* KPI global */}
                <div style={{display:'flex',gap:12,flexWrap:'wrap'}}>
                  <div className="kpi-card" style={{minWidth:180}}>
                    <div className="kpi-label">TOTAL CONTRATO</div>
                    <div className="kpi-value">{TOTAL_CONTRATO.toLocaleString('es-UY')}</div>
                    <div className="kpi-sub">unidades totales</div>
                  </div>
                  <div className="kpi-card" style={{minWidth:180}}>
                    <div className="kpi-label">UTILIZADO</div>
                    <div className="kpi-value">{totalUsado.toLocaleString('es-UY')}</div>
                    <div className="kpi-sub">{pctTotal.toFixed(1)}% del contrato</div>
                  </div>
                  <div className="kpi-card" style={{minWidth:180}}>
                    <div className="kpi-label">DISPONIBLE</div>
                    <div className="kpi-value">{(TOTAL_CONTRATO - totalUsado).toLocaleString('es-UY')}</div>
                    <div className="kpi-sub">{(100 - pctTotal).toFixed(1)}% restante</div>
                  </div>
                  {currentUser?.role !== 'admin-palacio' && (
                    <div className="kpi-card" style={{minWidth:180}}>
                      <div className="kpi-label">MONTO TOTAL ENTREGADO</div>
                      <div className="kpi-value" style={{fontSize:20}}>$ {data.reduce((s,r)=>s+(r.monto||0),0).toLocaleString('es-UY',{minimumFractionDigits:0,maximumFractionDigits:0})}</div>
                      <div className="kpi-sub">según precios del inventario</div>
                    </div>
                  )}
                </div>

                {/* Gráfica de barras verticales */}
                {(() => {
                  const isMonto = currentUser?.role !== 'admin-palacio' && pumaMetric === 'monto'
                  const maxVal = Math.max(...data.map(r => isMonto ? (r.monto||0) : r.unidades), 1)
                  const fmtVal = v => isMonto
                    ? '$ '+v.toLocaleString('es-UY',{minimumFractionDigits:0,maximumFractionDigits:0})
                    : v.toLocaleString('es-UY')+' uds.'
                  return (
                    <div className="card" style={{padding:'20px 24px'}}>
                      {/* Header con toggle */}
                      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:16}}>
                        <div style={{fontWeight:700,fontSize:13}}>
                          {isMonto ? 'Monto entregado por receptor' : 'Artículos por receptor · % sobre '+TOTAL_CONTRATO.toLocaleString('es-UY')+' totales'}
                        </div>
                        <div style={{display:'flex',gap:4,background:'#F0F0EC',borderRadius:8,padding:3}}>
                          {(currentUser?.role==='admin-palacio' ? [['unidades','Artículos']] : [['unidades','Artículos'],['monto','Monto $']]).map(([key,label]) => (
                            <button key={key} onClick={() => setPumaMetric(key)}
                              style={{padding:'4px 14px',borderRadius:6,border:'none',cursor:'pointer',fontSize:12,fontWeight:600,
                                background: pumaMetric===key ? '#121212' : 'transparent',
                                color: pumaMetric===key ? '#f2cb12' : '#6a6a62',
                                transition:'all .15s'}}>
                              {label}
                            </button>
                          ))}
                        </div>
                      </div>
                      <div style={{display:'flex',alignItems:'flex-end',gap:12,height:BAR_HEIGHT+40,overflowX:'auto',paddingBottom:4}}>
                        {/* Eje Y */}
                        <div style={{display:'flex',flexDirection:'column',justifyContent:'space-between',height:BAR_HEIGHT,alignItems:'flex-end',flexShrink:0,paddingRight:6}}>
                          {[100,75,50,25,0].map(v => (
                            <span key={v} style={{fontSize:10,color:'#aaa',lineHeight:1}}>
                              {isMonto
                                ? '$ '+(maxVal*v/100/1000).toFixed(0)+'k'
                                : v+'%'}
                            </span>
                          ))}
                        </div>
                        {/* Líneas guía + barras */}
                        <div style={{position:'relative',flex:1,height:BAR_HEIGHT,minWidth:0}}>
                          {[0,25,50,75,100].map(v => (
                            <div key={v} style={{position:'absolute',left:0,right:0,bottom:`${v}%`,borderTop:'1px dashed #E8E8E0',zIndex:0}} />
                          ))}
                          <div style={{display:'flex',alignItems:'flex-end',gap:8,height:'100%',position:'relative',zIndex:1}}>
                            {data.map(r => {
                              const val = isMonto ? (r.monto||0) : r.unidades
                              const barH = (val / maxVal) * BAR_HEIGHT
                              const color = RECEPTOR_COLORS[r.name]||'#999'
                              return (
                                <div key={r.name}
                                  onClick={() => { setDelFilterReceptor(r.name); setView('entregas') }}
                                  style={{display:'flex',flexDirection:'column',alignItems:'center',flex:1,minWidth:40,height:'100%',justifyContent:'flex-end',cursor:'pointer'}}
                                  title={`Ver entregas de ${r.name}`}
                                >
                                  <div style={{fontSize:12,fontWeight:800,color,marginBottom:1,whiteSpace:'nowrap',textAlign:'center',background:'rgba(255,255,255,0.85)',borderRadius:4,padding:'1px 4px',lineHeight:1.3}}>
                                    {isMonto
                                      ? (val>0 ? '$ '+val.toLocaleString('es-UY',{minimumFractionDigits:0,maximumFractionDigits:0}) : '—')
                                      : (r.pct.toFixed(1)+'%')}
                                  </div>
                                  <div style={{fontSize:11,fontWeight:600,color:'#444',marginBottom:3,whiteSpace:'nowrap',textAlign:'center',background:'rgba(255,255,255,0.85)',borderRadius:4,padding:'0px 3px',lineHeight:1.3}}>
                                    {isMonto ? (r.unidades>0 ? r.unidades.toLocaleString('es-UY')+' uds.' : '') : (r.unidades.toLocaleString('es-UY')+' uds.')}
                                  </div>
                                  <div style={{
                                    width:'100%', height: barH||2,
                                    background: color,
                                    borderRadius:'4px 4px 0 0',
                                    transition:'height .4s, filter .2s',
                                    minHeight: val>0 ? 4 : 2,
                                    opacity: val===0 ? 0.2 : 1
                                  }}
                                    onMouseEnter={e => e.currentTarget.style.filter='brightness(1.15)'}
                                    onMouseLeave={e => e.currentTarget.style.filter=''}
                                  />
                                </div>
                              )
                            })}
                          </div>
                        </div>
                      </div>
                      {/* Etiquetas eje X */}
                      <div style={{display:'flex',gap:8,marginLeft:42,marginTop:8}}>
                        {data.map(r => (
                          <div key={r.name} style={{flex:1,minWidth:40,display:'flex',flexDirection:'column',alignItems:'center',gap:3}}>
                            <div style={{width:8,height:8,borderRadius:'50%',background:RECEPTOR_COLORS[r.name]||'#999'}} />
                            <div style={{fontSize:10,fontWeight:700,color:'#1a1a1a',textAlign:'center',lineHeight:1.2,textTransform:'uppercase'}}>{r.name}</div>
                          </div>
                        ))}
                      </div>
                    </div>
                  )
                })()}
              </div>
            )
          })()}

          {/* INDUMENTARIA A PRÉSTAMO */}
          {view === 'prestamo-puma' && (() => {
            const RECEPTOR_ORDER = ['Protocolo','1° División','3° División','Juveniles','Femenino','Juveniles Femenino','Basket','Captación','Fútbol Sala Masculino','Fútbol Sala Femenino','Deportes Anexos','Funcionarios','Marketing','Sponsors','Canjes']
            const RECEPTOR_COLORS = {
              'Protocolo':             '#7BC67E',
              '1° División':           '#f2cb12',
              '3° División':           '#BDBDBD',
              'Juveniles':             '#5a5a5a',
              'Femenino':              '#9B59B6',
              'Juveniles Femenino':    '#C2185B',
              'Basket':                '#FF7043',
              'Captación':             '#4FC3F7',
              'Fútbol Sala Masculino': '#1565C0',
              'Fútbol Sala Femenino':  '#F48FB1',
              'Deportes Anexos':       '#E53935',
              'Funcionarios':          '#90A4AE',
              'Marketing':             '#26A69A',
              'Sponsors':              '#8D6E63',
              'Canjes':                '#78909C',
            }
            const pumaDeliveries = (db.deliveries||[]).filter(d => !d.excludePuma && d.status !== 'pendiente_separar')
            const data = RECEPTOR_ORDER.map(name => {
              const ds = pumaDeliveries.filter(d => d.receptor === name)
              const entregado = ds.reduce((s,d)=>s+d.lines.reduce((x,l)=>x+l.qty,0),0)
              const devuelto  = ds.reduce((s,d)=>{
                return s + (d.devoluciones||[]).reduce((x,dv)=>x+(dv.qty||0),0)
              },0)
              const enPrestamo = Math.max(0, entregado - devuelto)
              return { name, entregado, devuelto, enPrestamo }
            }).filter(r => r.entregado > 0)
            const totalEntregado = data.reduce((s,r)=>s+r.entregado,0)
            const totalDevuelto  = data.reduce((s,r)=>s+r.devuelto,0)
            const totalPrestamo  = data.reduce((s,r)=>s+r.enPrestamo,0)
            const maxVal = Math.max(...data.map(r=>r.devuelto),1)
            const BAR_HEIGHT = 220
            return (
              <div style={{display:'flex',flexDirection:'column',gap:20}}>
                {/* KPIs */}
                <div style={{display:'flex',gap:12,flexWrap:'wrap'}}>
                  <div className="kpi-card" style={{minWidth:160}}>
                    <div className="kpi-label">DEVUELTO</div>
                    <div className="kpi-value" style={{color:'#7BC67E'}}>{totalDevuelto.toLocaleString('es-UY')}</div>
                    <div className="kpi-sub">unidades ingresadas como usado</div>
                  </div>
                </div>
                {/* Gráfica */}
                {data.length === 0
                  ? <div className="card" style={{padding:32,textAlign:'center',color:'#8a8a82',fontSize:14}}>Sin devoluciones registradas todavía.</div>
                  : (
                  <div className="card" style={{padding:'20px 24px'}}>
                    <div style={{fontWeight:700,fontSize:13,marginBottom:16}}>Devoluciones por receptor</div>
                    <div style={{display:'flex',alignItems:'flex-end',gap:12,height:BAR_HEIGHT+40,overflowX:'auto',paddingBottom:4}}>
                      {/* Eje Y */}
                      <div style={{display:'flex',flexDirection:'column',justifyContent:'space-between',height:BAR_HEIGHT,alignItems:'flex-end',flexShrink:0,paddingRight:6}}>
                        {[100,75,50,25,0].map(v=>(
                          <span key={v} style={{fontSize:10,color:'#aaa',lineHeight:1}}>{Math.round(maxVal*v/100)}</span>
                        ))}
                      </div>
                      {/* Líneas guía + barras */}
                      <div style={{position:'relative',flex:1,height:BAR_HEIGHT,minWidth:0}}>
                        {[0,25,50,75,100].map(v=>(
                          <div key={v} style={{position:'absolute',left:0,right:0,bottom:`${v}%`,borderTop:'1px dashed #E8E8E0',zIndex:0}}/>
                        ))}
                        <div style={{display:'flex',alignItems:'flex-end',gap:8,height:'100%',position:'relative',zIndex:1}}>
                          {data.map(r => {
                            const devH  = (r.devuelto / maxVal) * BAR_HEIGHT
                            const color = RECEPTOR_COLORS[r.name]||'#999'
                            return (
                              <div key={r.name}
                                onClick={()=>{ setDelFilterReceptor(r.name); setView('entregas') }}
                                style={{display:'flex',flexDirection:'column',alignItems:'center',flex:1,minWidth:40,height:'100%',justifyContent:'flex-end',cursor:'pointer'}}
                                title={`${r.name}: ${r.devuelto} devuelto`}
                              >
                                <div style={{fontSize:11,fontWeight:700,color,marginBottom:2,background:'rgba(255,255,255,0.9)',borderRadius:4,padding:'1px 4px',lineHeight:1.3,textAlign:'center'}}>
                                  {r.devuelto}
                                </div>
                                <div style={{width:'100%',display:'flex',flexDirection:'column',alignItems:'stretch'}}>
                                  {devH > 0 && <div style={{height:devH,background:color,borderRadius:'4px 4px 0 0',transition:'height .4s'}}/>}
                                </div>
                              </div>
                            )
                          })}
                        </div>
                      </div>
                    </div>
                    {/* Eje X */}
                    <div style={{display:'flex',gap:8,marginLeft:42,marginTop:8}}>
                      {data.map(r=>(
                        <div key={r.name} style={{flex:1,minWidth:40,display:'flex',flexDirection:'column',alignItems:'center',gap:3}}>
                          <div style={{width:8,height:8,borderRadius:'50%',background:RECEPTOR_COLORS[r.name]||'#999'}}/>
                          <div style={{fontSize:10,fontWeight:700,color:'#1a1a1a',textAlign:'center',lineHeight:1.2,textTransform:'uppercase'}}>{r.name}</div>
                          <div style={{fontSize:10,color:'#7BC67E',fontWeight:600}}>{r.devuelto>0?`↩ ${r.devuelto}`:''}</div>
                        </div>
                      ))}
                    </div>
                    {/* Tabla resumen */}
                    <div style={{marginTop:20,overflowX:'auto'}}>
                      <table style={{width:'100%',borderCollapse:'collapse',fontSize:12}}>
                        <thead>
                          <tr style={{borderBottom:'2px solid #E7E7E3'}}>
                            {['Receptor','Devuelto'].map(h=>(
                              <th key={h} style={{padding:'6px 10px',textAlign:h==='Receptor'?'left':'right',color:'#8a8a82',fontWeight:700,textTransform:'uppercase',fontSize:10}}>{h}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {data.map(r=>(
                            <tr key={r.name} style={{borderBottom:'1px solid #F0F0EC'}}>
                              <td style={{padding:'7px 10px',fontWeight:600,color:RECEPTOR_COLORS[r.name]||'#1a1a1a'}}>{r.name}</td>
                              <td style={{padding:'7px 10px',textAlign:'right',color:'#7BC67E',fontWeight:r.devuelto>0?700:400}}>{r.devuelto>0?r.devuelto:'—'}</td>
                            </tr>
                          ))}
                          <tr style={{borderTop:'2px solid #E7E7E3',fontWeight:700}}>
                            <td style={{padding:'7px 10px'}}>TOTAL</td>
                            <td style={{padding:'7px 10px',textAlign:'right',color:'#7BC67E'}}>{totalDevuelto}</td>
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            )
          })()}

          {/* REPOSICIÓN CAMISETAS */}
          {view === 'reposiciones' && (
            <div style={{display:'flex',flexDirection:'column',gap:10}}>

              {/* Tab: Reposiciones */}
              {repTab === 'reposiciones' && (<>
                {(() => {
                  const totalEquipos = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
                  const totalShorts  = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
                  const totalExtras  = (db.descExtras||[]).reduce((acc,e)=>acc+(e.cantidad||1),0)
                  const totalDinero  = totalEquipos * PRECIO_CAMISETA + totalShorts * PRECIO_SHORT
                  const totalCamTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantCamiseta)||0),0),0)
                  const totalShtTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantShort)||0),0),0)
                  const mesActualKeyAdmin = cicloKey(today())
                  const mesNombreAdmin = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'][Number(mesActualKeyAdmin.split('/')[0])]
                  const repsDelMesAdmin = (db.reposiciones||[]).filter(r => cicloKey(r.fechaPartido||r.fecha||'') === mesActualKeyAdmin)
                  const totalEquiposMesAdmin = repsDelMesAdmin.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
                  const totalShortsMesAdmin  = repsDelMesAdmin.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
                  const totalExtrasCountMesAdmin = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKeyAdmin).reduce((acc,e)=>acc+(e.cantidad||1),0)
                  const totalExtrasMesAdmin  = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKeyAdmin).reduce((acc,e)=>acc+e.precio*(e.cantidad||1),0)
                  const totalDineroMesAdmin  = totalEquiposMesAdmin * PRECIO_CAMISETA + totalShortsMesAdmin * PRECIO_SHORT + totalExtrasMesAdmin
                  return (
                    <div style={{display:'flex',alignItems:'flex-start',gap:12,flexWrap:'wrap'}}>
                      <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepDesglose('camisetas')}>
                        <div className="kpi-label">CAMISETAS ENVIADAS</div>
                        <div className="kpi-value">{totalCamTodas}</div>
                        <div className="kpi-sub">en todas las entregas →</div>
                      </div>
                      <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepDesglose('shorts')}>
                        <div className="kpi-label">SHORTS ENVIADOS</div>
                        <div className="kpi-value">{totalShtTodas}</div>
                        <div className="kpi-sub">en todas las entregas →</div>
                      </div>
                      <div className="kpi-card" style={{alignSelf:'flex-start',cursor:'pointer',background:'#D6D6D0',border:'1px solid #121212'}} onClick={()=>setRepResumen('ambos')}>
                        <div className="kpi-label">INDUMENTARIA A DESCONTAR {mesNombreAdmin.toUpperCase()}</div>
                        <div style={{display:'flex',alignItems:'flex-end',gap:24,marginTop:6}}>
                          <div>
                            <div className="kpi-value">{totalEquiposMesAdmin}</div>
                            <div className="kpi-sub">camisetas →</div>
                          </div>
                          <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/>
                          <div>
                            <div className="kpi-value">{totalShortsMesAdmin}</div>
                            <div className="kpi-sub">shorts →</div>
                          </div>
                          <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/><div><div className="kpi-value">{totalExtrasCountMesAdmin}</div><div className="kpi-sub">extras →</div></div>
                        </div>
                      </div>
                      {!hideMoney && <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer',background:'#121212',color:'#f2cb12'}} onClick={()=>{ setResumenMesSel(mesActualKeyAdmin); setRepResumen('ambos') }}>
                        <div className="kpi-label" style={{color:'#f2cb12'}}>DESCUENTOS {mesNombreAdmin.toUpperCase()}</div>
                        <div className="kpi-value" style={{color:'#f2cb12'}}>$ {totalDineroMesAdmin.toLocaleString('es-UY')}</div>
                        <div className="kpi-sub" style={{color:'#f2cb12'}}>ver detalle →</div>
                      </div>}
                      <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepTab('plantel')}>
                        <div className="kpi-label">PLANTEL</div>
                        <div className="kpi-value">{(db.plantel||[]).filter(j=>j.nombre.trim().toLowerCase()!=='libre').length}</div>
                        <div className="kpi-sub">jugadores registrados →</div>
                      </div>
                      <div style={{display:'flex',flexDirection:'column',gap:8,alignSelf:'flex-start'}}>
                        <button className="btn btn-dark" onClick={openRepModal} disabled={!(db.plantel||[]).length} style={{opacity:(db.plantel||[]).length?1:0.5,cursor:(db.plantel||[]).length?'pointer':'not-allowed'}}>+ Nueva reposición</button>
                        <button className="btn btn-dark" onClick={()=>{setDescExtraForm({jugadorNombre:'',jugadorNumero:'',jugadorLibre:false,fecha:'',prendas:[{articulo:'',precio:0,cantidad:1,estampado:0}]});setDescExtraModal(true)}}>+ Descuento</button>
                        <button className="btn btn-ghost" style={{border:'1px solid #2d6a4f',color:'#2d6a4f',fontSize:12}} onClick={exportDescuentosPivot}>↓ Excel por partido</button>
                      </div>
                    </div>
                  )
                })()}
                {!(db.plantel||[]).length && (
                  <div style={{fontSize:13,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:8,padding:'10px 14px'}}>
                    Configurá el <button onClick={()=>setRepTab('plantel')} style={{background:'none',border:'none',fontWeight:700,color:'#7a5800',cursor:'pointer',padding:0,textDecoration:'underline'}}>plantel</button> primero para poder registrar reposiciones.
                  </div>
                )}
                {(db.reposiciones||[]).length === 0
                  ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>No hay reposiciones registradas aún.</div>
                  : (() => {
                    const torneos = [...new Set((db.reposiciones||[]).map(r=>r.torneo).filter(Boolean))]
                    const filtered = (db.reposiciones||[]).filter(r => !repFilterTorneo || r.torneo === repFilterTorneo)
                    return (
                      <>
                        {torneos.length > 0 && (
                          <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
                            <button className={`chip${repFilterTorneo===''?' active':''}`} onClick={() => setRepFilterTorneo('')}>Todos</button>
                            {torneos.map(t => (
                              <button key={t} className={`chip${repFilterTorneo===t?' active':''}`} onClick={() => setRepFilterTorneo(t)}>{t}</button>
                            ))}
                          </div>
                        )}
                        <div className="card" style={{padding:0,overflow:'hidden'}}>
                          <div className="table-header" style={{gridTemplateColumns:hideMoney?'110px 1fr 32px 70px 70px 36px':'110px 1fr 32px 70px 70px 120px 36px'}}>
                            <div>FECHA</div><div>CONCEPTO</div><div style={{textAlign:'center'}}>OBS.</div><div style={{textAlign:'right'}}>CAM.</div><div style={{textAlign:'right'}}>SHT.</div>{!hideMoney && <div style={{textAlign:'right'}}>DESCUENTOS</div>}<div/>
                          </div>
                          {filtered.length === 0
                            ? <div style={{color:'#8a8a82',fontSize:13,textAlign:'center',padding:'24px 0'}}>Sin reposiciones para este torneo.</div>
                            : filtered.map(r => {
                              const totCam = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
                              const totSht = (r.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
                              const equipoStr = [r.tipoCamisetaJugador, r.tipoCamisetaGolero].filter(Boolean).join(' / ')
                              const totalDesc = (r.jugadores||[]).reduce((s,j)=>s+getDescCam(j)*PRECIO_CAMISETA+getDescSht(j)*PRECIO_SHORT, 0)
                              const _isFinal = r.fechaTorneo!=null&&r.fechaTorneo!==''&&(r.fechaTorneo==='Final'||r.fechaTorneo==='NaN'||Number.isNaN(r.fechaTorneo))
                          const torneoStr = [_isFinal?'Final':null, r.torneo, !_isFinal&&r.fechaTorneo!=null&&r.fechaTorneo!==''?'F.'+r.fechaTorneo:null].filter(Boolean).join(' ')
                              return (
                              <div key={r.id} className="table-row" style={{gridTemplateColumns:hideMoney?'110px 1fr 32px 70px 70px 36px':'110px 1fr 32px 70px 70px 120px 36px',cursor:'pointer',padding:'10px 20px'}} onClick={() => setRepDetail(r)}>
                                <div>
                                  <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:12,color:'#1a1a1a',fontWeight:700}}>{r.fecha}</div>
                                  {r.fechaPartido && <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11,color:'#1a1a1a',marginTop:2}}>P: {r.fechaPartido}</div>}
                                </div>
                                <div style={{minWidth:0}}>
                                  <div style={{fontWeight:600,fontSize:13,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>
                                    {r.concepto}{torneoStr ? <span style={{fontWeight:400}}> — {torneoStr}</span> : ''}
                                  </div>
                                  {equipoStr && <div style={{fontSize:11,color:'#8a8a82',marginTop:2}}>{equipoStr}</div>}
                                </div>
                                <div style={{textAlign:'center'}}>{r.observaciones ? <span title={r.observaciones} style={{fontSize:15,color:'#8a8a82',cursor:'help'}}>ℹ</span> : null}</div>
                                <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:totCam>0?'#1a1a1a':'#ccc'}}>{totCam>0?totCam:'—'}</div>
                                <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:totSht>0?'#1a1a1a':'#ccc'}}>{totSht>0?totSht:'—'}</div>
                                {!hideMoney && <div style={{textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontSize:12,color:totalDesc>0?'#1a1a1a':'#ccc'}}>{totalDesc>0?'$'+totalDesc.toLocaleString('es-UY'):'—'}</div>}
                                <div style={{textAlign:'right',color:'#8a8a82',fontSize:18,lineHeight:1}}>›</div>
                              </div>
                              )
                            })
                          }
                        </div>
                      </>
                    )
                  })()
                }
              </>)}

              {/* Tab: Extras */}
              {repTab === 'extras' && (() => {
                  const totalEquipos = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
                  const totalShorts  = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
                  const totalExtras  = (db.descExtras||[]).reduce((acc,e)=>acc+(e.cantidad||1),0)
                  const totalCamTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantCamiseta)||0),0),0)
                  const totalShtTodas = (db.reposiciones||[]).reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+(Number(j.cantShort)||0),0),0)
                  const mesActualKeyAdmin = cicloKey(today())
                  const mesNombreAdmin = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'][Number(mesActualKeyAdmin.split('/')[0])]
                  const repsDelMesAdmin = (db.reposiciones||[]).filter(r => cicloKey(r.fechaPartido||r.fecha||'') === mesActualKeyAdmin)
                  const totalEquiposMesAdmin = repsDelMesAdmin.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescCam(j),0),0)
                  const totalShortsMesAdmin  = repsDelMesAdmin.reduce((acc,r)=>acc+(r.jugadores||[]).reduce((a,j)=>a+getDescSht(j),0),0)
                  const totalExtrasCountMesAdmin = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKeyAdmin).reduce((acc,e)=>acc+(e.cantidad||1),0)
                  const totalExtrasMesAdmin  = (db.descExtras||[]).filter(e=>cicloKey(e.fecha)===mesActualKeyAdmin).reduce((acc,e)=>acc+e.precio*(e.cantidad||1),0)
                  const totalDineroMesAdmin  = totalEquiposMesAdmin * PRECIO_CAMISETA + totalShortsMesAdmin * PRECIO_SHORT + totalExtrasMesAdmin
                  return (
                <div style={{display:'flex',flexDirection:'column',gap:12}}>
                  <div style={{display:'flex',flexWrap:'wrap',gap:12,alignItems:'flex-start'}}>
                    <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepDesglose('camisetas')}>
                      <div className="kpi-label">CAMISETAS ENVIADAS</div>
                      <div className="kpi-value">{totalCamTodas}</div>
                      <div className="kpi-sub">en todas las entregas →</div>
                    </div>
                    <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepDesglose('shorts')}>
                      <div className="kpi-label">SHORTS ENVIADOS</div>
                      <div className="kpi-value">{totalShtTodas}</div>
                      <div className="kpi-sub">en todas las entregas →</div>
                    </div>
                    <div className="kpi-card" style={{alignSelf:'flex-start',cursor:'pointer',background:'#D6D6D0',border:'1px solid #121212'}} onClick={()=>setRepResumen('ambos')}>
                      <div className="kpi-label">INDUMENTARIA A DESCONTAR {mesNombreAdmin.toUpperCase()}</div>
                      <div style={{display:'flex',alignItems:'flex-end',gap:24,marginTop:6}}>
                        <div><div className="kpi-value">{totalEquiposMesAdmin}</div><div className="kpi-sub">camisetas →</div></div>
                        <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/>
                        <div><div className="kpi-value">{totalShortsMesAdmin}</div><div className="kpi-sub">shorts →</div></div>
                        <div style={{width:1,background:'#B8B8B2',alignSelf:'stretch',marginBottom:4}}/><div><div className="kpi-value">{totalExtrasCountMesAdmin}</div><div className="kpi-sub">extras →</div></div>
                      </div>
                    </div>
                    {!hideMoney && <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer',background:'#121212',color:'#f2cb12'}} onClick={()=>{ setResumenMesSel(mesActualKeyAdmin); setRepResumen('ambos') }}>
                      <div className="kpi-label" style={{color:'#f2cb12'}}>DESCUENTOS {mesNombreAdmin.toUpperCase()}</div>
                      <div className="kpi-value" style={{color:'#f2cb12'}}>$ {totalDineroMesAdmin.toLocaleString('es-UY')}</div>
                      <div className="kpi-sub" style={{color:'#f2cb12'}}>ver detalle →</div>
                    </div>}
                    <div className="kpi-card" style={{alignSelf:'flex-start',minWidth:150,cursor:'pointer'}} onClick={()=>setRepTab('plantel')}>
                      <div className="kpi-label">PLANTEL</div>
                      <div className="kpi-value">{(db.plantel||[]).filter(j=>j.nombre.trim().toLowerCase()!=='libre').length}</div>
                      <div className="kpi-sub">jugadores registrados →</div>
                    </div>
                    <div style={{display:'flex',flexDirection:'column',gap:8,alignSelf:'flex-start'}}>
                      <button className="btn btn-dark" onClick={()=>{setDescExtraForm({jugadorNombre:'',jugadorNumero:'',jugadorLibre:false,fecha:'',prendas:[{articulo:'',precio:0,cantidad:1,estampado:0}]});setDescExtraModal(true)}}>+ Descuento</button>
                    </div>
                  </div>
                  {(db.descExtras||[]).length === 0
                    ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>Sin descuentos adicionales registrados.</div>
                    : (() => {
                        const _sorted2 = [...(db.descExtras||[])].sort((a,b)=>{const[da,ma,ya]=a.fecha.split('/');const[db2,mb,yb]=b.fecha.split('/');return(yb-ya)||((mb-ma)||(db2-da))})
                        const _gMap2 = {}; const _gOrder2 = []
                        _sorted2.forEach(e=>{ const k=e.jugadorNombre+'|'+e.fecha; if(!_gMap2[k]){_gMap2[k]={k,fecha:e.fecha,jugadorNombre:e.jugadorNombre,jugadorNumero:e.jugadorNumero,items:[]};_gOrder2.push(k)} _gMap2[k].items.push(e) })
                        return (
                          <div className="card" style={{padding:0,overflow:'hidden'}}>
                            <div style={{overflowX:'auto'}}>
                              <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                                <thead>
                                  <tr style={{background:'#2a2a2a',color:'#f2cb12'}}>
                                    <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>FECHA</th>
                                    <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>JUGADOR</th>
                                    <th style={{padding:'7px 12px',textAlign:'left',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>PRENDAS</th>
                                    <th style={{padding:'7px 12px',textAlign:'right',fontSize:11,fontWeight:600,letterSpacing:'.04em'}}>TOTAL</th>
                                    <th style={{padding:'7px 12px'}}></th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {_gOrder2.map((k,gi)=>{
                                    const g=_gMap2[k]
                                    const total=g.items.reduce((s,e)=>s+e.precio*(e.cantidad||1),0)
                                    const resumen=g.items.map(e=>`${e.articulo}${(e.cantidad||1)>1?' ×'+(e.cantidad||1):''}`).join(', ')
                                    return (
                                      <tr key={k} onClick={()=>setDescExtraDetail(g)} style={{borderBottom:'1px solid #F0F0EC',background:gi%2===0?'#fff':'#FAFAF8',cursor:'pointer'}}>
                                        <td style={{padding:'8px 12px',fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>{g.fecha}</td>
                                        <td style={{padding:'8px 12px',fontWeight:500,whiteSpace:'nowrap'}}>
                                          <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11,color:'#8a8a82',marginRight:6}}>{g.jugadorNumero}</span>{g.jugadorNombre}
                                        </td>
                                        <td style={{padding:'8px 12px',fontSize:12,color:'#5a5a50'}}>{resumen}</td>
                                        <td style={{padding:'8px 12px',textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontWeight:700}}>$ {total.toLocaleString('es-UY')}</td>
                                        <td style={{padding:'8px 10px',textAlign:'right',fontSize:11,color:'#8a8a82'}}>›</td>
                                      </tr>
                                    )
                                  })}
                                </tbody>
                              </table>
                            </div>
                          </div>
                        )
                      })()
                  }
                </div>
              )
              })()}

              {/* Tab: Plantel */}
              {repTab === 'plantel' && (<>
                <div style={{display:'flex',alignItems:'flex-start',gap:24,flexWrap:'wrap'}}>
                  {/* Tabla */}
                  <div style={{flex:'0 0 auto',minWidth:0}}>
                    <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4,marginBottom:8}}>INDUMENTARIA DE JUEGO</div>
                    <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:8}}>
                      <span style={{fontSize:12.5,color:'#8a8a82'}}>Talles de camiseta y short de juego</span>
                      <div style={{display:'flex',gap:8}}>
                        {(db.plantel||[]).length > 0 && <button className="btn" onClick={downloadPlantelExcel} style={{fontSize:12.5}}>⬇ Excel</button>}
                        <button className="btn btn-dark" onClick={() => { setPlantelForm({id:null,numero:'',nombre:'',posicion:'Jugador',talleCamiseta:'L',cantCamiseta:1,talleShort:'L',cantShort:1}); setPlantelModalSection(null); setPlantelModal(true) }}>+ Jugador</button>
                      </div>
                    </div>
                    {(db.plantel||[]).length === 0
                      ? <div style={{color:'#8a8a82',fontSize:14,textAlign:'center',padding:'40px 0'}}>No hay jugadores en el plantel.</div>
                      : (
                        <div className="card" style={{padding:0,overflow:'hidden',width:'max-content'}}>
                          <div style={{display:'grid',gridTemplateColumns:'50px max-content 80px 90px 90px 72px'}}>
                            {['Nº','NOMBRE','POSICIÓN','CAMISETA','SHORT',''].map((h,i)=>(
                              <div key={i} style={{padding:'11px 20px',background:'#121212',color:'#f2cb12',fontWeight:700,fontSize:11,letterSpacing:'.04em',whiteSpace:'nowrap'}}>{h}</div>
                            ))}
                            {(db.plantel||[]).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).map(j => {
                              const isLibre = j.nombre.trim().toLowerCase()==='libre'
                              const isGolero = j.posicion==='Golero'
                              const hovered = plantelHoverRow===j.id
                              const baseBg = isLibre?'#3a3a3a':isGolero?'#A5D6A7':'#fff'
                              const bg = hovered?(isLibre?'#4a4a4a':isGolero?'#B5E6B7':'#FCFBF4'):baseBg
                              const textColor = isLibre?'#888':'#1a1a1a'
                              const cell = {background:bg,padding:'13px 20px',borderBottom:'1px solid #F0F0EC',fontSize:13.5,color:textColor,cursor:'pointer',transition:'background 0.12s',display:'flex',alignItems:'center'}
                              const rowEvents = {onMouseEnter:()=>setPlantelHoverRow(j.id),onMouseLeave:()=>setPlantelHoverRow(null),onClick:()=>setSelectedPlantelId(j.id)}
                              return (
                                <Fragment key={j.id}>
                                  <div style={{...cell,fontWeight:800,fontSize:15}} {...rowEvents}>{j.numero||'—'}</div>
                                  <div style={{...cell,fontWeight:700,fontStyle:isLibre?'italic':undefined,textTransform:isLibre?undefined:'uppercase',whiteSpace:'nowrap'}} {...rowEvents}>{j.nombre}</div>
                                  <div style={{...cell,fontSize:12}} {...rowEvents}>{j.posicion||'Jugador'}</div>
                                  <div style={cell} {...rowEvents}>{j.talleCamiseta}{(j.cantCamiseta||1)>1?<span style={{color:'#8a8a82',fontSize:11,marginLeft:4}}>×{j.cantCamiseta}</span>:null}</div>
                                  <div style={cell} {...rowEvents}>{j.talleShort}{(j.cantShort||1)>1?<span style={{color:'#8a8a82',fontSize:11,marginLeft:4}}>×{j.cantShort}</span>:null}</div>
                                  <div style={{...cell,gap:6,justifyContent:'flex-end',cursor:'default'}} onMouseEnter={rowEvents.onMouseEnter} onMouseLeave={rowEvents.onMouseLeave}>
                                    <button onClick={e=>{e.stopPropagation();setPlantelForm({...j,cantCamiseta:j.cantCamiseta||1,cantShort:j.cantShort||1});setPlantelModalSection('juego');setPlantelModal(true)}} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px'}}>✎</button>
                                    <button onClick={e=>{e.stopPropagation();deletePlantelJugador(j.id)}} style={{background:'none',border:'none',cursor:'pointer',color:'#C2473D',fontSize:16,fontWeight:700,padding:'2px 4px'}}>×</button>
                                  </div>
                                </Fragment>
                              )
                            })}
                          </div>
                        </div>
                      )
                    }
                  </div>
                  {/* Resumen de talles */}
                  {(db.plantel||[]).length > 0 && (() => {
                    const jugadores = (db.plantel||[]).filter(j => j.nombre.trim().toLowerCase() !== 'libre')
                    const contarTalles = campo => {
                      const counts = {}
                      jugadores.forEach(j => { const t = j[campo]; if(t) counts[t] = (counts[t]||0)+1 })
                      return Object.entries(counts).sort((a,b) => TALLE_ORDER.indexOf(a[0]) - TALLE_ORDER.indexOf(b[0]))
                    }
                    const tallesCam = contarTalles('talleCamiseta')
                    const tallesSht = contarTalles('talleShort')
                    const maxCam = Math.max(...tallesCam.map(([,v])=>v), 1)
                    const maxSht = Math.max(...tallesSht.map(([,v])=>v), 1)
                    const BarFila = ({talle, qty, max, campo}) => (
                      <div onClick={() => setTalleDetalle({campo, talle})}
                        style={{display:'flex',alignItems:'center',gap:8,marginBottom:6,cursor:'pointer',borderRadius:6,padding:'2px 0'}}>
                        <div style={{width:28,fontWeight:700,fontSize:13,textAlign:'right',flexShrink:0}}>{talle}</div>
                        <div style={{flex:1,background:'#ECECE8',borderRadius:4,height:22,overflow:'hidden'}}>
                          <div style={{width:`${(qty/max)*100}%`,background:'#f2cb12',height:'100%',borderRadius:4,minWidth:4}}/>
                        </div>
                        <div style={{width:20,fontWeight:700,fontSize:13,flexShrink:0}}>{qty}</div>
                      </div>
                    )
                    const ranking = (() => {
                      const counts = {}
                      ;(db.reposiciones||[]).forEach(r => {
                        ;(r.jugadores||[]).forEach(j => {
                          const nombre = j.nombre?.trim()
                          if (!nombre) return
                          const cam = getDescCam(j)
                          const sht = getDescSht(j)
                          const total = cam + sht
                          if (total > 0) {
                            if (!counts[nombre]) counts[nombre] = {total:0, monto:0}
                            counts[nombre].total += total
                            counts[nombre].monto += cam * PRECIO_CAMISETA + sht * PRECIO_SHORT
                          }
                        })
                      })
                      return Object.entries(counts).sort((a,b) => b[1].total-a[1].total).slice(0,15)
                    })()
                    return (
                      <div style={{display:'flex',gap:20,flexWrap:'wrap',alignItems:'flex-start',paddingTop:36}}>
                        <div className="card" style={{padding:'16px 20px',minWidth:200}}>
                          <div style={{fontSize:12,fontWeight:700,color:'#121212',letterSpacing:'.04em',marginBottom:12,textAlign:'center'}}>TALLES CAMISETA</div>
                          {tallesCam.map(([t,q]) => <BarFila key={t} talle={t} qty={q} max={maxCam} campo="talleCamiseta"/>)}
                        </div>
                        <div className="card" style={{padding:'16px 20px',minWidth:200}}>
                          <div style={{fontSize:12,fontWeight:700,color:'#121212',letterSpacing:'.04em',marginBottom:12,textAlign:'center'}}>TALLES SHORT</div>
                          {tallesSht.map(([t,q]) => <BarFila key={t} talle={t} qty={q} max={maxSht} campo="talleShort"/>)}
                        </div>
                        {ranking.length > 0 && (
                          <div className="card" style={{padding:'16px 20px',minWidth:300,maxWidth:460}}>
                            <div style={{fontSize:12,fontWeight:700,color:'#121212',letterSpacing:'.04em',marginBottom:8,textAlign:'center'}}>TOP PRENDAS ENTREGADAS POR JUGADOR</div>
                            <div style={{display:'grid',gridTemplateColumns:'28px 1fr 44px',gap:'0 8px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',padding:'0 0 6px',borderBottom:'2px solid #ECECE8',marginBottom:2}}>
                              <span style={{textAlign:'right'}}>#</span>
                              <span>NOMBRE</span>
                              <span style={{textAlign:'center'}}>PRENDAS</span>
                            </div>
                            {ranking.map(([nombre, {total, monto}]) => {
                              const jug = jugadores.find(j => j.nombre.trim().toLowerCase() === nombre.toLowerCase())
                              return (
                                <div key={nombre} onClick={()=>setRankingDetalle(nombre)} style={{display:'grid',gridTemplateColumns:'28px 1fr 44px',gap:'0 8px',alignItems:'center',padding:'6px 0',borderBottom:'1px solid #ECECE8',cursor:'pointer',borderRadius:4,transition:'background .1s'}}
                                  onMouseEnter={e=>e.currentTarget.style.background='#F8F8F4'}
                                  onMouseLeave={e=>e.currentTarget.style.background='transparent'}>
                                  <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,textAlign:'right',color:'#121212'}}>{jug?.numero||'—'}</span>
                                  <span style={{fontWeight:600,fontSize:12,textTransform:'uppercase',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',color:jug?'inherit':'#999'}}>
                                    {nombre}
                                    {!jug && <button onClick={e=>{e.stopPropagation();setRepararRanking(nombre)}} style={{background:'#EA580C',color:'#fff',border:'none',borderRadius:4,padding:'1px 5px',fontSize:10,fontWeight:700,cursor:'pointer',marginLeft:4}}>!</button>}
                                  </span>
                                  <span style={{background:'#f2cb12',borderRadius:20,padding:'2px 6px',fontWeight:700,fontSize:12,textAlign:'center'}}>{total}</span>
                                </div>
                              )
                            })}
                          </div>
                        )}
                      </div>
                    )
                  })()}
                </div>
                {/* Tablas ENTRENAMIENTO y CASUAL */}
                {(db.plantel||[]).filter(j=>j.nombre.trim().toLowerCase()!=='libre').length > 0 && (() => {
                  const jugadores = (db.plantel||[]).filter(j=>j.nombre.trim().toLowerCase()!=='libre').sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
                  const tblHeader = (cols) => cols.map((h,i)=>(<div key={i} style={{padding:'10px 16px',background:'#121212',color:'#f2cb12',fontWeight:700,fontSize:11,letterSpacing:'.04em',whiteSpace:'nowrap'}}>{h}</div>))
                  const cell = {padding:'10px 16px',borderBottom:'1px solid #F0F0EC',fontSize:13,background:'#fff'}
                  const val = (j, cat, field) => (j[cat]||{})[field] || <span style={{color:'#ccc'}}>—</span>
                  const editBtn = (j, section) => (
                    <button onClick={e=>{e.stopPropagation();setPlantelForm({...j,cantCamiseta:j.cantCamiseta||1,cantShort:j.cantShort||1});setPlantelModalSection(section||null);setPlantelModal(true)}}
                      style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px'}}>✎</button>
                  )
                  return (<>
                    <div style={{marginTop:32}}>
                      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:12}}>
                        <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4}}>INDUMENTARIA ENTRENAMIENTO</div>
                        {jugadores.length > 0 && <button className="btn" onClick={downloadEntrenamientoExcel} style={{fontSize:12.5}}>⬇ Excel</button>}
                      </div>
                      <div style={{overflowX:'auto'}}>
                        <div className="card" style={{padding:0,overflow:'hidden',width:'max-content'}}>
                          <div style={{display:'grid',gridTemplateColumns:'50px max-content 85px 85px 105px 85px 95px 110px 85px 48px'}}>
                            {tblHeader(['Nº','NOMBRE','REMERA','BUZO','CAMP.LLUVIA','SHORT','PANTALÓN','REM.TÉRMICA','CALZA',''])}
                            {jugadores.map(j=>(
                              <Fragment key={j.id}>
                                <div style={{...cell,fontWeight:800,fontSize:15}}>{j.numero||'—'}</div>
                                <div style={{...cell,fontWeight:700,textTransform:'uppercase',whiteSpace:'nowrap'}}>{j.nombre}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','remera')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','buzo')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','camperaLluvia')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','short')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','pantalon')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','remeraTermica')}</div>
                                <div style={cell}>{val(j,'tallesEntrenamiento','calza')}</div>
                                <div style={{...cell,justifyContent:'center',display:'flex'}}>{editBtn(j,'entrenamiento')}</div>
                              </Fragment>
                            ))}
                          </div>
                        </div>
                      </div>
                    </div>
                    <div style={{marginTop:24,paddingBottom:24}}>
                      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:12}}>
                        <div style={{fontSize:12,fontWeight:700,letterSpacing:'.05em',color:'#121212',background:'#f2cb12',display:'inline-block',padding:'3px 12px',borderRadius:4}}>INDUMENTARIA CASUAL</div>
                        {jugadores.length > 0 && <button className="btn" onClick={downloadCasualExcel} style={{fontSize:12.5}}>⬇ Excel</button>}
                      </div>
                      <div style={{overflowX:'auto'}}>
                        <div className="card" style={{padding:0,overflow:'hidden',width:'max-content'}}>
                          <div style={{display:'grid',gridTemplateColumns:'50px max-content 85px 95px 95px 85px 48px'}}>
                            {tblHeader(['Nº','NOMBRE','REMERA','CAMPERA','PANTALÓN','SHORT',''])}
                            {jugadores.map(j=>(
                              <Fragment key={j.id}>
                                <div style={{...cell,fontWeight:800,fontSize:15}}>{j.numero||'—'}</div>
                                <div style={{...cell,fontWeight:700,textTransform:'uppercase',whiteSpace:'nowrap'}}>{j.nombre}</div>
                                <div style={cell}>{val(j,'tallesCasual','remera')}</div>
                                <div style={cell}>{val(j,'tallesCasual','campera')}</div>
                                <div style={cell}>{val(j,'tallesCasual','pantalon')}</div>
                                <div style={cell}>{val(j,'tallesCasual','short')}</div>
                                <div style={{...cell,justifyContent:'center',display:'flex'}}>{editBtn(j,'casual')}</div>
                              </Fragment>
                            ))}
                          </div>
                        </div>
                      </div>
                    </div>
                  </>)
                })()}
              </>)}
            </div>
          )}
        </div>
      </div>

      {/* ===== MODALES ===== */}

      {/* Modal: Descuentos de jugador */}
      {selectedPlantelId && (() => {
        const j = (db.plantel||[]).find(x => x.id === selectedPlantelId)
        if (!j) return null
        const reps = (db.reposiciones||[])
          .filter(r => (r.jugadores||[]).some(jj => jj.nombre === j.nombre || (j.numero && String(jj.numero) === String(j.numero))))
          .sort((a,b) => (b.fecha||'').localeCompare(a.fecha||''))
        return (
          <div className="modal-backdrop" onClick={() => setSelectedPlantelId(null)}>
            <div className="modal modal-md" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <div>
                  <div className="modal-title">{j.nombre}</div>
                  <div style={{fontSize:12.5,color:'#8a8a82',marginTop:2}}>
                    Nº {j.numero} · {j.posicion||'Jugador'} · Cam. {j.talleCamiseta} · Short {j.talleShort}
                  </div>
                </div>
                <button className="modal-close" onClick={() => setSelectedPlantelId(null)}>×</button>
              </div>
              <div className="modal-body" style={{padding:0,maxHeight:'65vh',overflowY:'auto'}}>
                {reps.length === 0
                  ? <div style={{padding:24,textAlign:'center',color:'#8a8a82',fontSize:13}}>Sin reposiciones registradas para este jugador.</div>
                  : <>
                    <div style={{display:'grid',gridTemplateColumns:'95px 1fr 60px 60px',background:'#121212',padding:'6px 16px',gap:8,alignItems:'center'}}>
                      <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em'}}>FECHA</div>
                      <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em'}}>CONCEPTO</div>
                      <div style={{display:'flex',flexDirection:'column',alignItems:'center',gap:1}}>
                        <div style={{fontSize:9,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em'}}>DESCUENTO</div>
                        <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em'}}>CAMISETA</div>
                      </div>
                      <div style={{display:'flex',flexDirection:'column',alignItems:'center',gap:1}}>
                        <div style={{fontSize:9,color:'transparent'}}>DESCUENTO</div>
                        <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em'}}>SHORT</div>
                      </div>
                    </div>
                    {reps.map(r => {
                      const jj = (r.jugadores||[]).find(x => x.nombre === j.nombre || (j.numero && String(x.numero) === String(j.numero)))
                      if (!jj) return null
                      const dc = getDescCam(jj)
                      const ds = getDescSht(jj)
                      const badge = (discCount, total) => {
                        const none = discCount === 0
                        const all = discCount >= total && total > 0
                        const partial = !none && !all
                        const bg = none?'#FBEAE8':partial?'#FFF8D6':'#E8F5E9'
                        const col = none?'#C2473D':partial?'#7a5800':'#2e7d32'
                        const bord = none?'#ef9a9a':partial?'#f2cb12':'#A5D6A7'
                        return <span style={{background:bg,color:col,border:`1px solid ${bord}`,borderRadius:4,padding:'2px 8px',fontSize:11,fontWeight:700}}>{none?'NO':partial?discCount:'SÍ'}</span>
                      }
                      return (
                        <div key={r.id} style={{display:'grid',gridTemplateColumns:'95px 1fr 60px 60px',padding:'10px 16px',borderBottom:'1px solid #F0F0EC',alignItems:'center',gap:8}}>
                          <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11.5,color:'#6a6a62'}}>{r.fecha}</div>
                          <div>
                            <div style={{fontWeight:600,fontSize:13}}>{r.concepto}</div>
                            {r.torneo && <div style={{fontSize:11,color:'#8a8a82'}}>{r.torneo}{r.fechaTorneo?(r.fechaTorneo==='Final'||r.fechaTorneo==='NaN'||Number.isNaN(r.fechaTorneo)?' · Final':` · Fecha ${r.fechaTorneo}`):''}</div>}
                          </div>
                          <div style={{textAlign:'center'}}>{badge(dc, Number(jj.cantCamiseta)||0)}</div>
                          <div style={{textAlign:'center'}}>{badge(ds, Number(jj.cantShort)||0)}</div>
                        </div>
                      )
                    })}
                  </>
                }
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => setSelectedPlantelId(null)}>Cerrar</button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Detalle de entrega */}
      {selectedDeliveryId && (() => {
        const d = deliveryRows.find(x => x.id === selectedDeliveryId)
        if (!d) return null
        const st = d.status || 'aceptado'
        const stStyle = st==='pendiente'
          ? {background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}
          : st==='rechazado'
          ? {background:'#FBEAE8',color:'#C2473D',border:'1px solid #C2473D'}
          : st==='pendiente_separar'
          ? {background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B'}
          : {background:'#EDF7F2',color:'#2e9b5e',border:'1px solid #2e9b5e'}
        const stLabel = st==='pendiente'?'Pendiente':st==='rechazado'?'Rechazado':st==='pendiente_separar'?'Pend. separar':'Aceptado'
        return (
          <div className="modal-backdrop" onClick={() => setSelectedDeliveryId(null)}>
            <div className="modal modal-md" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <div>
                  <div className="modal-title">{d.persona}</div>
                  <div style={{fontSize:12.5,color:'#8a8a82',marginTop:2}}>
                    {d.receptor}
                    {d.receptor === 'Deportes Anexos' && (
                      disciplinaEdit !== null
                        ? <span style={{marginLeft:6,display:'inline-flex',gap:4,alignItems:'center'}}>
                            <select className="field-input" value={disciplinaEdit} onChange={e=>setDisciplinaEdit(e.target.value)}
                              autoFocus style={{fontSize:12,padding:'2px 6px',width:170}}>
                              <option value="">— Seleccioná —</option>
                              {DISCIPLINAS_DEPORTES_ANEXOS.map(d => <option key={d} value={d}>{d}</option>)}
                            </select>
                            <button onClick={()=>saveDisciplinaEdit(d.id)} style={{background:'#f2cb12',border:'none',borderRadius:4,padding:'2px 8px',fontWeight:700,fontSize:11,cursor:'pointer'}}>✓</button>
                            <button onClick={()=>setDisciplinaEdit(null)} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:13}}>✕</button>
                          </span>
                        : <span>
                            {d.disciplina ? ' · ' + d.disciplina : <span style={{color:'#C2473D',fontSize:11,marginLeft:4}}>sin disciplina</span>}
                            <button onClick={()=>setDisciplinaEdit(d.disciplina||'')} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:13,marginLeft:4,padding:'0 2px'}}>✎</button>
                          </span>
                    )}
                    {d.receptor !== 'Deportes Anexos' && d.disciplina ? ' · ' + d.disciplina : ''}
                    {' · '}{d.fecha}
                  </div>
                  {d.obs && <div style={{fontSize:13,color:'#4a4a42',marginTop:4,fontStyle:'italic'}}>"{d.obs}"</div>}
                  {d.creadoPor && <div style={{fontSize:12,color:'#aaa',marginTop:2}}>Registrado por: {d.creadoPor}</div>}
                </div>
                <span style={{...stStyle,borderRadius:5,padding:'3px 9px',fontSize:11,fontWeight:700,marginLeft:'auto',marginRight:12,whiteSpace:'nowrap'}}>{stLabel}</span>
                <button className="modal-close" onClick={() => setSelectedDeliveryId(null)}>×</button>
              </div>
              <div className="modal-body" style={{padding:0}}>
                <div style={{display:'grid',gridTemplateColumns:'1fr 60px 55px',background:'#121212',padding:'9px 20px'}}>
                  <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em'}}>PRENDA</div>
                  <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em',textAlign:'center'}}>TALLE</div>
                  <div style={{fontSize:11,fontWeight:700,color:'#f2cb12',letterSpacing:'.04em',textAlign:'right'}}>CANT.</div>
                </div>
                {st === 'rechazado' && d.motivoRechazo && (
                  <div style={{padding:'10px 20px',background:'#FBEAE8',borderBottom:'1px solid #f5c6c3',fontSize:13,color:'#C2473D'}}>
                    <b>Motivo de rechazo:</b> {d.motivoRechazo}
                  </div>
                )}
                {d.lines.map((l, i) => (
                  <div key={i} style={{display:'grid',gridTemplateColumns:'1fr 60px 55px',padding:'11px 20px',borderBottom:'1px solid #F0F0EC',alignItems:'center'}}>
                    <div>
                      <div style={{fontWeight:600,fontSize:13.5}}>{l.name || l.code}</div>
                      {l.ubic && <div style={{fontSize:11.5,color:'#8a8a82',marginTop:2}}>Ubic. {l.ubic}</div>}
                    </div>
                    <div style={{textAlign:'center',fontWeight:700,fontSize:13}}>{l.talle}</div>
                    <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',fontSize:14}}>{l.qty}</div>
                  </div>
                ))}
                <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'12px 20px',background:'#FAFAF8',borderTop:'2px solid #E7E7E3'}}>
                  <span style={{fontSize:13,color:'#6a6a62',fontWeight:600}}>Total unidades</span>
                  <span style={{fontWeight:800,fontSize:16,fontFamily:'IBM Plex Mono,monospace'}}>{d.totalUd}</span>
                </div>
                {!hideMoney && d.paga === 'si' && d.monto > 0 && (
                  <div style={{padding:'10px 20px',background:'#F0FAF4',borderTop:'1px solid #b6e4c8',fontSize:13,color:'#1a5c33'}}>
                    {d.estampados?.length > 0 && (d.estampadoCosto||0) > 0 && (
                      <>
                        <div style={{display:'flex',justifyContent:'space-between',marginBottom:4}}>
                          <span>Indumentaria (50%)</span>
                          <span>$ {(d.monto-(d.estampadoCosto||0)).toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                        </div>
                        {d.estampados.map((e,i) => {
                          const c = String(e.numero||'').replace(/\D/g,'').length*180+(e.nombre?200:0)
                          if(!c) return null
                          const desc = [e.numero&&`núm. ${e.numero}`, e.nombre&&'nombre'].filter(Boolean).join(' + ')
                          return (
                            <div key={i} style={{display:'flex',justifyContent:'space-between',marginBottom:2,fontSize:12}}>
                              <span style={{color:'#2e7d4f'}}>· Prenda #{i+1}{desc?` (${desc})`:''}</span>
                              <span>$ {c.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                            </div>
                          )
                        })}
                        <div style={{borderTop:'1px solid #b6e4c8',marginTop:5,paddingTop:6,display:'flex',justifyContent:'space-between',alignItems:'center'}}>
                          <span style={{fontWeight:600}}>Total a cobrar</span>
                          <span style={{fontWeight:800,fontSize:15}}>$ {d.monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                        </div>
                      </>
                    )}
                    {(!d.estampados?.length || !(d.estampadoCosto||0)) && (
                      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}>
                        <span style={{fontWeight:600}}>Total a cobrar</span>
                        <span style={{fontWeight:800,fontSize:15}}>$ {d.monto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                      </div>
                    )}
                  </div>
                )}
              </div>
              <div className="modal-footer">
                {st !== 'pendiente_separar' && <button className="btn btn-ghost" onClick={() => setSelectedDeliveryId(null)}>Cerrar</button>}
                <button className="btn btn-ghost" style={{border:'1px solid #7a5800',color:'#7a5800'}} onClick={() => openPrintWindow(buildRemitoHtml(d.lines, d.persona, d.receptor, d.disciplina, d.fecha, d.obs, d.paga, d.monto))}>↓ Remito</button>
                {!isSoloVista && (
                  <button className="btn" style={{background:'#5a5a50',color:'#fff',fontWeight:700}}
                    onClick={() => setDevModal({delivery:d, step: d.lines.length === 1 ? 'ubicacion' : 'select', selectedLines: d.lines.length === 1 ? [0] : [], lineQtys: d.lines.length === 1 ? {0: d.lines[0].qty} : {}, estante:'1', altura:'A', ubicacion:'1A'})}>
                    ↩ Devolución
                  </button>
                )}
                {!isSoloVista && st === 'pendiente_separar' && (
                  <button className="btn" style={{background:'#f2cb12',color:'#121212',fontWeight:700}}
                    onClick={() => confirmarSeparar(d.id)}>✓ Confirmar entrega</button>
                )}
                {!isSoloVista && st === 'pendiente_separar' && (
                  <button className="btn btn-ghost" onClick={() => openPrintWindow(buildPedidoHtml(d.lines, d.persona, d.receptor, d.disciplina, d.fecha))}>🖨 Reimprimir</button>
                )}
                {!isSoloVista && st !== 'pendiente_separar' && <button className="btn" onClick={() => { setEditDelivery({id:d.id,persona:d.persona,fecha:d.fecha,paga:d.paga,obs:d.obs||'',receptor:d.receptor,toUser:d.toUser||'',lines:d.lines.map(l=>({...l}))}); setSelectedDeliveryId(null) }}>✎ Editar</button>}
                {!isSoloVista && <button className="btn btn-red" onClick={() => { setSelectedDeliveryId(null); askDeleteDelivery(d.id) }}>Eliminar entrega</button>}
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Editar entrega */}
      {editDelivery && (
        <div className="modal-backdrop" onClick={() => setEditDelivery(null)}>
          <div className="modal" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Editar entrega</div>
              <button className="modal-close" onClick={() => setEditDelivery(null)}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14,maxHeight:'70vh',overflowY:'auto'}}>
              <div className="form-group">
                <label className="field-label">Nombre</label>
                <input className="field-input" value={editDelivery.persona} autoFocus
                  onChange={e => setEditDelivery(p => ({...p, persona:e.target.value}))}
                  onKeyDown={e => e.key==='Enter' && saveEditDelivery()} />
              </div>
              <div className="form-group">
                <label className="field-label">Fecha</label>
                <input className="field-input" type="date" value={editDelivery.fecha}
                  onChange={e => setEditDelivery(p => ({...p, fecha:e.target.value}))} />
              </div>
              <div className="form-group">
                <label className="field-label">Receptor</label>
                <select className="field-input" value={editDelivery.receptor||''}
                  onChange={e => setEditDelivery(p => ({...p, receptor:e.target.value, paga:e.target.value==='Protocolo'?(p.paga||'no'):null}))}>
                  {RECEPTORES.map(o => <option key={o} value={o}>{o}</option>)}
                </select>
              </div>
              {!hideMoney && editDelivery.receptor === 'Protocolo' && (
                <div className="form-group">
                  <label className="field-label">Paga</label>
                  <div style={{display:'flex',gap:8}}>
                    {[['si','SÍ'],['no','NO']].map(([v,l]) => (
                      <button key={v} className={`talle-btn${editDelivery.paga===v?' active':''}`}
                        style={{flex:1,padding:'9px 0',fontSize:13,fontWeight:700}}
                        onClick={() => setEditDelivery(p => ({...p, paga:v}))}>
                        {l}
                      </button>
                    ))}
                  </div>
                </div>
              )}
              <div className="form-group">
                <label className="field-label">Usuario receptor <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <select className="field-input" value={editDelivery.toUser||''}
                  onChange={e => setEditDelivery(p => ({...p, toUser:e.target.value}))}>
                  <option value="">Sin usuario asignado</option>
                  {(db.users||[]).filter(u=>u.status==='aprobado').sort((a,b)=>(a.displayName||a.username).localeCompare(b.displayName||b.username,'es')).map(u=>(
                    <option key={u.username} value={u.username}>{u.displayName||u.username}</option>
                  ))}
                </select>
              </div>
              <div className="form-group">
                <label className="field-label">Observaciones <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <textarea className="field-input" value={editDelivery.obs||''} onChange={e => setEditDelivery(p => ({...p, obs:e.target.value}))}
                  placeholder="Ej. Entrega para partido del sábado" rows={2}
                  style={{resize:'vertical',minHeight:60,fontFamily:'inherit',fontSize:14}} />
              </div>
              <div className="form-group">
                <label className="field-label">Artículos entregados <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(poner 0 para eliminar)</span></label>
                <div style={{display:'flex',flexDirection:'column',gap:6}}>
                  {(editDelivery.lines||[]).map((l,i) => (
                    <div key={i} style={{display:'flex',alignItems:'center',gap:10,background:'#F8F8F4',borderRadius:6,padding:'8px 12px'}}>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontWeight:600,fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{l.name||l.code}</div>
                        <div style={{fontSize:12,color:'#8a8a82'}}>Talle {l.talle}</div>
                      </div>
                      <input type="number" min="0" value={l.qty}
                        style={{width:64,textAlign:'center',padding:'5px 8px',borderRadius:6,border:'1.5px solid #E0E0DA',fontSize:14,fontWeight:700}}
                        onChange={e => {
                          const qty = Math.max(0, parseInt(e.target.value)||0)
                          setEditDelivery(p => ({...p, lines: p.lines.map((x,j) => j===i ? {...x,qty} : x)}))
                        }} />
                      <span style={{fontSize:12,color:'#8a8a82',minWidth:12}}>u.</span>
                    </div>
                  ))}
                </div>
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={() => setEditDelivery(null)}>Cancelar</button>
              <button className="btn btn-dark" onClick={saveEditDelivery}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Camiseta Utilería */}
      {utiModal && (
        <div className="modal-backdrop" onClick={()=>setUtiModal(false)}>
          <div className="modal modal-sm" onClick={e=>e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">{utiForm.id !== null ? 'Editar camiseta' : 'Nueva camiseta'}</div>
              <button className="modal-close" onClick={()=>setUtiModal(false)}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:12}}>
              <div className="form-group">
                <label className="field-label">Tipo</label>
                <div style={{display:'flex',gap:8}}>
                  {['JUGADOR','GOLERO'].map(t => (
                    <button key={t} className={`talle-btn${utiForm.tipo===t?' active':''}`}
                      style={{flex:1,padding:'10px 0',fontSize:13,fontWeight:700}}
                      onClick={()=>setUtiForm(p=>({...p,tipo:t,modelo:''}))}>
                      {t}
                    </button>
                  ))}
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Competición</label>
                <select className="field-input" value={utiForm.competicion} onChange={e=>setUtiForm(p=>({...p,competicion:e.target.value}))}>
                  {COMPETICIONES.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>
              <div className="form-cols-2" style={{gridTemplateColumns:'1fr 1fr 0.7fr'}}>
                <div className="form-group">
                  <label className="field-label">Número</label>
                  <input className="field-input" value={utiForm.numero} onChange={e=>setUtiForm(p=>({...p,numero:e.target.value}))} placeholder="10" />
                </div>
                <div className="form-group">
                  <label className="field-label">Talle</label>
                  <select className="field-input" value={utiForm.talle} onChange={e=>setUtiForm(p=>({...p,talle:e.target.value}))}>
                    {['S','M','L','XL'].map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div className="form-group">
                  <label className="field-label">Cantidad</label>
                  <input type="number" min="1" className="field-input" value={utiForm.cantidad ?? 1} onChange={e=>setUtiForm(p=>({...p,cantidad:Math.max(1, Number(e.target.value)||1)}))} />
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Jugador / Asignado</label>
                <input className="field-input" value={utiForm.jugador} onChange={e=>setUtiForm(p=>({...p,jugador:e.target.value}))} placeholder="Nombre del jugador" />
              </div>
              <div className="form-group">
                <label className="field-label">Estampado</label>
                <input className="field-input" value={utiForm.estampado} onChange={e=>setUtiForm(p=>({...p,estampado:e.target.value}))} placeholder="" />
              </div>
              <div className="form-group">
                <label className="field-label">Temporada</label>
                <select className="field-input" value={utiForm.temporada} onChange={e=>setUtiForm(p=>({...p,temporada:e.target.value}))}>
                  <option value="">Seleccionar…</option>
                  {['2012/2013','2013/2014','2014/2015','2015/2016','2016','2017','2018','2019','2020','2021','2022','2023','2024','2025','2026'].map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
              <div className="form-group">
                <label className="field-label">Modelo</label>
                <select className="field-input" value={utiForm.modelo} onChange={e=>setUtiForm(p=>({...p,modelo:e.target.value}))}>
                  <option value="">Seleccionar…</option>
                  {(utiForm.tipo==='GOLERO' ? MODELOS_GOLERO : MODELOS_JUGADOR).map(m => <option key={m} value={m}>{m}</option>)}
                </select>
              </div>
              <div className="form-group">
                <label className="field-label">Parches</label>
                <input className="field-input" value={utiForm.parches} onChange={e=>setUtiForm(p=>({...p,parches:e.target.value}))} placeholder="" />
              </div>
              <div className="form-group">
                <label className="field-label">Observaciones</label>
                <input className="field-input" value={utiForm.detalle} onChange={e=>setUtiForm(p=>({...p,detalle:e.target.value}))} placeholder="" />
              </div>
              <div className="form-group">
                <label className="field-label">Ubicación</label>
                <div style={{display:'flex',gap:8,alignItems:'center',flexWrap:'wrap'}}>
                  <div style={{display:'flex',gap:6,alignItems:'center',flex:1}}>
                    <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Estantería</span>
                    <select className="field-input" style={{flex:1}} value={utiForm.utiEstante} onChange={e=>setUtiForm(p=>({...p,utiEstante:e.target.value}))}>
                      {UT_ESTANTES.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                  <div style={{display:'flex',gap:6,alignItems:'center',flex:1}}>
                    <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Altura</span>
                    <select className="field-input" style={{flex:1}} value={utiForm.utiAltura} onChange={e=>setUtiForm(p=>({...p,utiAltura:e.target.value}))}>
                      {UT_ALTURAS.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                  <div style={{fontSize:13,fontWeight:700,fontFamily:'IBM Plex Mono,monospace',background:'#121212',color:'#f2cb12',borderRadius:6,padding:'4px 10px',whiteSpace:'nowrap'}}>
                    {utiForm.utiEstante + utiForm.utiAltura}
                  </div>
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Fotos <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional · máx. 6)</span></label>
                {(utiForm.photos||[]).length > 0 && (
                  <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(90px,1fr))',gap:8,marginBottom:8}}>
                    {(utiForm.photos||[]).map((src,i) => (
                      <div key={i} style={{position:'relative'}}>
                        <img src={src} alt={`foto ${i+1}`} style={{width:'100%',aspectRatio:'1',objectFit:'cover',borderRadius:8,border:'1px solid #E0E0DA'}} />
                        <button type="button" onClick={()=>setUtiForm(p=>({...p,photos:p.photos.filter((_,j)=>j!==i)}))}
                          style={{position:'absolute',top:4,right:4,width:20,height:20,borderRadius:'50%',border:'none',background:'rgba(0,0,0,0.55)',color:'#fff',fontSize:11,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',lineHeight:1}}>✕</button>
                      </div>
                    ))}
                  </div>
                )}
                {(utiForm.photos||[]).length < 6 && (
                  <label style={{display:'flex',alignItems:'center',gap:10,cursor:'pointer',padding:'10px 14px',border:'2px dashed #E0E0DA',borderRadius:8,color:'#8a8a82',fontSize:13}}>
                    <span style={{fontSize:20}}>📷</span>
                    <span>{(utiForm.photos||[]).length === 0 ? 'Subir foto…' : 'Agregar otra foto…'}</span>
                    <input type="file" accept="image/*" multiple style={{display:'none'}} onChange={async e => {
                      const files = [...(e.target.files||[])].slice(0, 6-(utiForm.photos||[]).length)
                      showToast('Subiendo foto…')
                      const urls = (await Promise.all(files.map(compressImage))).filter(Boolean)
                      setUtiForm(p => ({...p, photos:[...(p.photos||[]),...urls].slice(0,6)}))
                      e.target.value = ''
                    }} />
                  </label>
                )}
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={()=>setUtiModal(false)}>Cancelar</button>
              <button className="btn btn-dark" onClick={saveUti}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Ficha de camiseta (utilería) */}
      {utiDetalle && (() => {
        const c = utiDetalle
        const campo = (label, value) => (
          <div>
            <div style={{fontSize:10,fontWeight:700,color:'#8a8a82',letterSpacing:.4,marginBottom:2}}>{label}</div>
            <div style={{fontSize:14,fontWeight:600,color:'#1a1a1a'}}>{value || <span style={{color:'#ccc',fontWeight:400}}>—</span>}</div>
          </div>
        )
        const filas = [
          ['Temporada', c.temporada],
          ['Modelo', c.modelo],
          ['Talle', c.talle],
          ['Competición', c.competicion],
          ['Estampado', c.estampado],
          ['Parches', c.parches],
          ['Ubicación', c.ubic],
          ['Cantidad', c.cantidad ?? 1],
        ]
        return (
          <div className="modal-backdrop" onClick={()=>setUtiDetalle(null)}>
            <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:500,width:'96%',padding:0,overflow:'hidden'}}>
              {/* Header negro */}
              <div style={{background:'#121212',padding:'18px 20px',display:'flex',justifyContent:'space-between',alignItems:'flex-start'}}>
                <div>
                  <div style={{fontSize:10,fontWeight:700,color:'#f2cb12',letterSpacing:1.2,marginBottom:5}}>CAMISETA UTILERÍA</div>
                  <div style={{fontSize:20,fontWeight:700,color:'#ffffff',lineHeight:1.1}}>
                    {c.modelo||'—'}
                    {c.temporada && <span style={{color:'#f2cb12',marginLeft:8,fontWeight:600,fontSize:16}}>{c.temporada}</span>}
                  </div>
                </div>
                <button onClick={()=>setUtiDetalle(null)} style={{background:'none',border:'none',color:'#8a8a82',fontSize:24,cursor:'pointer',lineHeight:1,padding:0,marginTop:-2}}>×</button>
              </div>

              <div style={{padding:'18px 20px',display:'flex',flexDirection:'column',gap:14}}>
                {/* Fotos */}
                {(c.photos||[]).length > 0 ? (
                  <div style={{display:'grid',gridTemplateColumns:(c.photos||[]).length===1?'1fr':'repeat(2,1fr)',gap:8}}>
                    {c.photos.map((src,i) => (
                      <img key={i} src={src} alt={`foto ${i+1}`} style={{width:'100%',aspectRatio:'4/3',objectFit:'cover',borderRadius:8,border:'1px solid #E0E0DA',cursor:'pointer'}}
                        onClick={()=>setPhotoPreview({photos:c.photos,idx:i})} />
                    ))}
                  </div>
                ) : (
                  <div style={{width:'100%',padding:'18px 0',textAlign:'center',color:'#C0C0BA',border:'1px dashed #E0E0DA',borderRadius:8,fontSize:13}}>Sin fotos</div>
                )}

                {/* Jugador */}
                <div style={{display:'flex',alignItems:'center',gap:14,background:'#F8F8F4',borderRadius:8,padding:'12px 14px',border:'1px solid #EBEBE5'}}>
                  {c.numero
                    ? <div style={{fontFamily:'IBM Plex Mono,monospace',fontSize:30,fontWeight:800,color:'#121212',lineHeight:1,minWidth:50}}># {c.numero}</div>
                    : null}
                  <div style={{flex:1}}>
                    <div style={{fontSize:15,fontWeight:700,color:'#1a1a1a',marginBottom:5}}>{c.jugador||<span style={{fontStyle:'italic',color:'#aaa',fontWeight:400}}>Sin asignar</span>}</div>
                    <div style={{display:'flex',gap:6}}>
                      {c.tipo && <span style={{fontSize:11,fontWeight:700,background:c.tipo==='GOLERO'?'#EDF7F2':'#EFEFEB',color:c.tipo==='GOLERO'?'#2e9b5e':'#5a5a52',border:'1px solid '+(c.tipo==='GOLERO'?'#2e9b5e':'#DEDED8'),borderRadius:4,padding:'2px 7px'}}>{c.tipo}</span>}
                    </div>
                  </div>
                </div>

                {/* Datos */}
                <div style={{border:'1px solid #EBEBE5',borderRadius:8,overflow:'hidden'}}>
                  {filas.map(([label,val],i) => (
                    <div key={i} style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'10px 14px',borderBottom:i<filas.length-1?'1px solid #F2F2EE':'none',background:i%2===0?'#ffffff':'#FAFAF8'}}>
                      <span style={{fontSize:11,fontWeight:700,color:'#9a9a92',letterSpacing:.3}}>{label.toUpperCase()}</span>
                      <span style={{fontSize:13,fontWeight:600,color:'#1a1a1a'}}>{val||<span style={{color:'#ccc',fontWeight:400}}>—</span>}</span>
                    </div>
                  ))}
                </div>

                {/* Observaciones */}
                {c.detalle && (
                  <div style={{background:'#FFFBEA',border:'1px solid #F0E08A',borderRadius:8,padding:'10px 14px'}}>
                    <div style={{fontSize:10,fontWeight:700,color:'#9a7a10',letterSpacing:.5,marginBottom:4}}>OBSERVACIONES</div>
                    <div style={{fontSize:13,color:'#3a3a34',lineHeight:1.5}}>{c.detalle}</div>
                  </div>
                )}
              </div>

              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={()=>setUtiDetalle(null)}>Cerrar</button>
                {!isSoloVista && <button className="btn btn-dark" onClick={()=>{
                  const ubicMatch = (c.ubic||'').match(/^(\d+)([A-E])$/)
                  setUtiForm({...c, photos:c.photos||[], utiEstante:ubicMatch?ubicMatch[1]:'1', utiAltura:ubicMatch?ubicMatch[2]:'A'})
                  setUtiDetalle(null)
                  setUtiModal(true)
                }}>Editar</button>}
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Nueva Reposición Camisetas */}
      {repModal && (
        <div className="modal-backdrop" onClick={closeRepModal}>
          <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:600,width:'96%'}}>
            <div className="modal-header">
              <div className="modal-title">{repForm.editId ? 'Editar reposición' : 'Nueva reposición'}</div>
              <button className="modal-close" onClick={closeRepModal}>×</button>
            </div>
            <div className="modal-body" style={{maxHeight:'70vh',overflowY:'auto'}}>
              <div className="form-group">
                <label className="field-label">Concepto</label>
                <input className="field-input" value={repForm.concepto} onChange={e => setRepForm(p=>({...p,concepto:e.target.value}))} placeholder="Ej. Reposición vs. Danubio" autoFocus />
              </div>
              {/* Torneo y Fecha */}
              <div style={{display:'flex',gap:12,marginTop:4,alignItems:'flex-end'}}>
                <div className="form-group" style={{flex:1,marginBottom:0}}>
                  <label className="field-label">Torneo</label>
                  <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
                    {['APERTURA','CLAUSURA','INTERMEDIO','COPA AUF','LIBERTADORES','SUDAMERICANA'].map(t=>(
                      <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,torneo:t,fechaTorneo:(TORNEO_FECHAS[t]||['1'])[0]}))}
                        style={{padding:'6px 10px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                          borderColor:repForm.torneo===t?'#f2cb12':'#ECECE8',
                          background:repForm.torneo===t?'#FFF8D6':'#fff',
                          color:repForm.torneo===t?'#7a5800':'#8a8a82'}}>
                        {t}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="form-group" style={{marginBottom:0}}>
                  <label className="field-label">Fecha</label>
                  <select className="field-input" value={repForm.fechaTorneo} onChange={e=>setRepForm(p=>({...p,fechaTorneo:e.target.value}))}>
                    {(TORNEO_FECHAS[repForm.torneo]||[]).map(f=><option key={f} value={f}>{f}</option>)}
                  </select>
                </div>
              </div>
              {/* Fecha Partido — siempre visible */}
              <div className="form-group" style={{marginTop:10}}>
                <label className="field-label">Fecha Partido <span style={{fontWeight:400,color:'#8a8a82'}}>(DD/MM/YYYY — opcional, define el mes para descuentos)</span></label>
                <input className="field-input" value={repForm.fechaPartido||''} onChange={e=>setRepForm(p=>({...p,fechaPartido:e.target.value}))} placeholder="Ej. 31/07/2025" style={{maxWidth:160}} />
              </div>
              {/* Selector de tipo de camiseta — uno por posición */}
              <div style={{display:'flex',gap:16,marginTop:14}}>
                <div style={{flex:1}}>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',marginBottom:6}}>EQUIPO JUGADORES</div>
                  <div style={{display:'flex',gap:6}}>
                    {REP_TIPOS_JUGADOR.map(t=>(
                      <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,tipoCamisetaJugador:t}))}
                        style={{flex:1,padding:'6px 4px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                          borderColor:repForm.tipoCamisetaJugador===t?'#f2cb12':'#ECECE8',
                          background:repForm.tipoCamisetaJugador===t?'#FFF8D6':'#fff',
                          color:repForm.tipoCamisetaJugador===t?'#7a5800':'#8a8a82'}}>
                        {t}
                      </button>
                    ))}
                  </div>
                </div>
                <div style={{flex:1}}>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',marginBottom:6}}>EQUIPO GOLEROS</div>
                  <div style={{display:'flex',gap:6}}>
                    {REP_TIPOS_GOLERO.map(t=>(
                      <button key={t} type="button" onClick={()=>setRepForm(p=>({...p,tipoCamisetaGolero:t}))}
                        style={{flex:1,padding:'6px 4px',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:11,cursor:'pointer',
                          borderColor:repForm.tipoCamisetaGolero===t?'#f2cb12':'#ECECE8',
                          background:repForm.tipoCamisetaGolero===t?'#FFF8D6':'#fff',
                          color:repForm.tipoCamisetaGolero===t?'#7a5800':'#8a8a82'}}>
                        {t}
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              <div style={{marginTop:16}}>
                <div style={{display:'flex',alignItems:'center',justifyContent:'flex-end',gap:6,marginBottom:4}}>
                  <span style={{fontSize:11,fontWeight:700,color:'#5a5a50'}}>Descuentos:</span>
                  <button type="button" onClick={()=>setTodosDescuentos(null)} style={{padding:'3px 12px',borderRadius:5,border:'2px solid #2d6a4f',background:'#d8f3dc',color:'#1b4332',fontWeight:700,fontSize:11,cursor:'pointer'}}>SÍ</button>
                  <button type="button" onClick={()=>setTodosDescuentos(0)} style={{padding:'3px 12px',borderRadius:5,border:'2px solid #ccc',background:'#f5f5f5',color:'#999',fontWeight:700,fontSize:11,cursor:'pointer'}}>NO</button>
                </div>
                <div style={{display:'grid',gridTemplateColumns:'40px 1fr 62px 38px 62px 38px',gap:4,marginBottom:4,fontSize:10,fontWeight:700,color:'#8a8a82',padding:'4px 6px',background:'#F5F5F0',borderRadius:6}}>
                  <div>Nº</div><div>NOMBRE</div><div style={{textAlign:'center'}}>CAM.</div><div style={{textAlign:'center'}}>DC</div><div style={{textAlign:'center'}}>SHT.</div><div style={{textAlign:'center'}}>DS</div>
                </div>
                {repForm.rows.map((r, i) => {
                  const hasQty = Number(r.cantCamiseta)>0 || Number(r.cantShort)>0
                  const isLibre = r.nombre.trim().toLowerCase()==='libre'
                  return (
                    <div key={i} style={{display:'grid',gridTemplateColumns:'40px 1fr 62px 38px 62px 38px',gap:4,marginBottom:3,alignItems:'center',padding:'5px 6px',borderRadius:6,
                      background:isLibre?'#3a3a3a':hasQty?'#FFFDF0':'transparent',border:hasQty?'1px solid #f2cb12':'1px solid transparent'}}>
                      <div style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,color:isLibre?'#888':undefined}}>{r.numero||'—'}</div>
                      <div>
                        <span style={{fontWeight:600,fontSize:13,color:isLibre?'#888':undefined,fontStyle:isLibre?'italic':undefined}}>{r.nombre}</span>
                        {!isLibre && <span style={{fontSize:10,color:'#aaa',marginLeft:6}}>{r.posicion||'Jugador'}</span>}
                      </div>
                      <input className="field-input mono" type="number" min="0" value={r.cantCamiseta}
                        onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,cantCamiseta:e.target.value}:x)}))}
                        placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                      {!isLibre
                        ? <input className="field-input mono" type="number" min="0"
                            value={r.descuentoCamiseta===null||r.descuentoCamiseta===undefined?'':r.descuentoCamiseta}
                            onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,descuentoCamiseta:e.target.value===''?null:Number(e.target.value)}:x)}))}
                            placeholder={r.cantCamiseta||'—'} title="Cantidad con descuento (vacío = todas)"
                            style={{textAlign:'center',padding:'5px 2px'}} />
                        : <div/>}
                      <input className="field-input mono" type="number" min="0" value={r.cantShort}
                        onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,cantShort:e.target.value}:x)}))}
                        placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                      {!isLibre
                        ? <input className="field-input mono" type="number" min="0"
                            value={r.descuentoShort===null||r.descuentoShort===undefined?'':r.descuentoShort}
                            onChange={e=>setRepForm(p=>({...p,rows:p.rows.map((x,ix)=>ix===i?{...x,descuentoShort:e.target.value===''?null:Number(e.target.value)}:x)}))}
                            placeholder={r.cantShort||'—'} title="Cantidad con descuento (vacío = todas)"
                            style={{textAlign:'center',padding:'5px 2px'}} />
                        : <div/>}
                    </div>
                  )
                })}
              </div>
              {/* Camisetas adicionales (juveniles / números no fijos) */}
              <div style={{marginTop:16,borderTop:'1px dashed #E0E0D8',paddingTop:12}}>
                <div style={{fontSize:10,fontWeight:700,color:'#8a8a82',letterSpacing:'.05em',marginBottom:8}}>CAMISETAS ADICIONALES</div>
                {(repForm.extraRows||[]).map((r,i) => {
                  const hasQty = Number(r.cantCamiseta)>0 || Number(r.cantShort)>0
                  const upd = (field,val) => setRepForm(p=>({...p,extraRows:p.extraRows.map((x,ix)=>ix===i?{...x,[field]:val}:x)}))
                  const rem = () => setRepForm(p=>({...p,extraRows:p.extraRows.filter((_,ix)=>ix!==i)}))
                  return (
                    <div key={i} style={{display:'grid',gridTemplateColumns:'46px 1fr 54px 52px 36px 54px 52px 36px 24px',gap:4,marginBottom:4,alignItems:'center',padding:'5px 6px',borderRadius:6,
                      background:hasQty?'#FFFDF0':'#F9F9F6',border:hasQty?'1px solid #f2cb12':'1px solid #E8E8E0'}}>
                      <input className="field-input mono" value={r.numero} onChange={e=>upd('numero',e.target.value)}
                        placeholder="Nº" style={{textAlign:'center',padding:'5px 2px',fontWeight:700}} />
                      <input className="field-input" value={r.nombre} onChange={e=>upd('nombre',e.target.value)}
                        placeholder="Nombre (opcional)" style={{padding:'5px 6px',fontSize:12}} />
                      <select className="field-input" value={r.talleCamiseta} onChange={e=>upd('talleCamiseta',e.target.value)} style={{padding:'5px 2px',fontSize:11}}>
                        {[...TALLES_ADULTO,...TALLES_NINO].map(t=><option key={t} value={t}>{t}</option>)}
                      </select>
                      <input className="field-input mono" type="number" min="0" value={r.cantCamiseta} onChange={e=>upd('cantCamiseta',e.target.value)}
                        placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                      <input className="field-input mono" type="number" min="0"
                        value={r.descuentoCamiseta===null||r.descuentoCamiseta===undefined?'':r.descuentoCamiseta}
                        onChange={e=>upd('descuentoCamiseta',e.target.value===''?null:Number(e.target.value))}
                        placeholder={r.cantCamiseta||'—'} title="Cantidad con descuento (vacío = todas)"
                        style={{textAlign:'center',padding:'5px 2px'}} />
                      <select className="field-input" value={r.talleShort} onChange={e=>upd('talleShort',e.target.value)} style={{padding:'5px 2px',fontSize:11}}>
                        {[...TALLES_ADULTO,...TALLES_NINO].map(t=><option key={t} value={t}>{t}</option>)}
                      </select>
                      <input className="field-input mono" type="number" min="0" value={r.cantShort} onChange={e=>upd('cantShort',e.target.value)}
                        placeholder="0" style={{textAlign:'center',padding:'5px 2px'}} />
                      <input className="field-input mono" type="number" min="0"
                        value={r.descuentoShort===null||r.descuentoShort===undefined?'':r.descuentoShort}
                        onChange={e=>upd('descuentoShort',e.target.value===''?null:Number(e.target.value))}
                        placeholder={r.cantShort||'—'} title="Cantidad con descuento (vacío = todas)"
                        style={{textAlign:'center',padding:'5px 2px'}} />
                      <button type="button" onClick={rem} style={{padding:'4px',border:'none',background:'none',cursor:'pointer',color:'#C00',fontSize:18,lineHeight:1,textAlign:'center'}}>×</button>
                    </div>
                  )
                })}
                <button type="button"
                  onClick={()=>setRepForm(p=>({...p,extraRows:[...(p.extraRows||[]),{numero:'',nombre:'',talleCamiseta:'L',talleShort:'L',cantCamiseta:'',cantShort:'',descuentoCamiseta:null,descuentoShort:null}]}))}
                  style={{marginTop:4,padding:'7px 14px',borderRadius:6,border:'1px dashed #C0C0B8',background:'transparent',color:'#666',fontSize:12,cursor:'pointer',fontWeight:600}}>
                  + Agregar camiseta
                </button>
              </div>
              {/* Observaciones */}
              <div style={{marginTop:16,borderTop:'1px dashed #E0E0D8',paddingTop:12}}>
                <label className="field-label">Observaciones <span style={{fontWeight:400,color:'#8a8a82'}}>(opcional)</span></label>
                <textarea className="field-input" rows={3} value={repForm.observaciones||''}
                  onChange={e=>setRepForm(p=>({...p,observaciones:e.target.value}))}
                  placeholder="Notas internas sobre esta reposición..."
                  style={{resize:'vertical',fontFamily:'inherit',fontSize:13,lineHeight:1.5}} />
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeRepModal} disabled={repSaving}>Cancelar</button>
              <button className="btn btn-dark" onClick={saveReposicion} disabled={repSaving}>{repSaving ? 'Guardando…' : (repForm.editId ? 'Guardar cambios' : 'Guardar reposición')}</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Detalle Descuento Extra */}
      {descExtraDetail && (
        <div className="modal-backdrop" onClick={() => setDescExtraDetail(null)}>
          <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:480,width:'96%'}}>
            <div className="modal-header">
              <div>
                <div style={{fontWeight:700,fontSize:16}}>
                  <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:13,color:'#8a8a82',marginRight:8}}>{descExtraDetail.jugadorNumero}</span>
                  {descExtraDetail.jugadorNombre}
                </div>
                <div style={{fontSize:12,color:'#8a8a82',marginTop:2}}>{descExtraDetail.fecha}</div>
              </div>
              <button className="modal-close" onClick={() => setDescExtraDetail(null)}>×</button>
            </div>
            <div className="modal-body" style={{maxHeight:'60vh',overflowY:'auto',padding:'12px 16px'}}>
              <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                <thead>
                  <tr style={{color:'#8a8a82',fontSize:11,textTransform:'uppercase',borderBottom:'1px solid #E0E0D8'}}>
                    <th style={{padding:'4px 8px 8px',textAlign:'left',fontWeight:600}}>Prenda</th>
                    <th style={{padding:'4px 8px 8px',textAlign:'center',fontWeight:600}}>Cant.</th>
                    <th style={{padding:'4px 8px 8px',textAlign:'right',fontWeight:600}}>Total</th>
                    <th style={{padding:'4px 4px 8px'}}></th>
                  </tr>
                </thead>
                <tbody>
                  {descExtraDetail.items.map(e => (
                    <tr key={e.id} style={{borderBottom:'1px solid #F0F0EC'}}>
                      <td style={{padding:'9px 8px'}}>
                        <div style={{fontWeight:500}}>{e.articulo}</div>
                        {e.observaciones && <div style={{fontSize:11,color:'#8a8a82',fontStyle:'italic',marginTop:2}}>{e.observaciones}</div>}
                      </td>
                      <td style={{padding:'9px 8px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace'}}>{e.cantidad||1}</td>
                      {!hideMoney && <td style={{padding:'9px 8px',textAlign:'right',fontFamily:'IBM Plex Mono,monospace',fontWeight:700}}>$ {(e.precio*(e.cantidad||1)).toLocaleString('es-UY')}</td>}
                      <td style={{padding:'9px 4px',textAlign:'right',whiteSpace:'nowrap'}}>
                        <button onClick={() => { setDescExtraForm({...e,observaciones:e.observaciones||''}); setDescExtraModal(true) }} title="Editar" style={{background:'none',border:'none',cursor:'pointer',color:'#5a5a50',fontSize:14,padding:'2px 5px'}}>✎</button>
                        <button onClick={() => { deleteDescExtra(e.id); setDescExtraDetail(p => p.items.length===1 ? null : {...p, items: p.items.filter(x=>x.id!==e.id)}) }} title="Eliminar" style={{background:'none',border:'none',cursor:'pointer',color:'#c0392b',fontSize:16,padding:'2px 5px',lineHeight:1}}>×</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {!hideMoney && <div style={{textAlign:'right',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',fontSize:14,padding:'10px 8px 0',borderTop:'2px solid #E0E0D8',marginTop:4}}>
                Total: $ {descExtraDetail.items.reduce((s,e)=>s+e.precio*(e.cantidad||1),0).toLocaleString('es-UY')}
              </div>}
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={() => setDescExtraDetail(null)}>Cerrar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Detalle Reposición */}
      {repDetail && (
        <div className="modal-backdrop" onClick={() => setRepDetail(null)}>
          <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:580,width:'96%'}}>
            <div className="modal-header">
              <div style={{flex:1,minWidth:0}}>
                {repConceptoEdit !== null ? (
                  <div style={{display:'flex',gap:6,alignItems:'center'}}>
                    <input className="field-input" value={repConceptoEdit} onChange={e=>setRepConceptoEdit(e.target.value)}
                      onKeyDown={e=>{if(e.key==='Enter')saveRepConcepto();if(e.key==='Escape')setRepConceptoEdit(null)}}
                      autoFocus style={{fontWeight:700,fontSize:16,flex:1}} />
                    <button className="btn btn-dark" style={{padding:'6px 12px',fontSize:13}} onClick={saveRepConcepto}>✓</button>
                    <button className="btn btn-ghost" style={{padding:'6px 10px',fontSize:13}} onClick={()=>setRepConceptoEdit(null)}>✕</button>
                  </div>
                ) : (
                  <div style={{display:'flex',alignItems:'center',gap:8}}>
                    <div className="modal-title">{repDetail.concepto}</div>
                    <button onClick={()=>setRepConceptoEdit(repDetail.concepto)} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:14,padding:'2px 4px',lineHeight:1}}>✎</button>
                  </div>
                )}
                <div style={{fontSize:12.5,color:'#8a8a82',marginTop:2}}>
                  {repDetail.fecha}{repDetail.creadoPor ? ' · '+repDetail.creadoPor : ''}
                  {repDetail.torneo && <span style={{marginLeft:8,fontWeight:700,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:4,padding:'1px 7px',fontSize:11}}>
                    {(()=>{const _f=repDetail.fechaTorneo;const _fin=_f&&(_f==='Final'||_f==='NaN'||Number.isNaN(_f));return _fin?'Final '+repDetail.torneo:repDetail.torneo+(_f?' · Fecha '+_f:'')})()}
                  </span>}
                </div>
              </div>
              <button className="modal-close" onClick={() => { setRepConceptoEdit(null); setRepDetail(null) }}>×</button>
            </div>
            <div className="modal-body" style={{maxHeight:'60vh',overflowY:'auto'}}>
              {/* Tipos de camiseta usados en esta reposición */}
              {(repDetail.tipoCamisetaJugador||repDetail.tipoCamisetaGolero) && (
                <div style={{display:'flex',gap:8,marginBottom:12,flexWrap:'wrap'}}>
                  {repDetail.tipoCamisetaJugador && (
                    <span style={{fontSize:12,fontWeight:700,background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:5,padding:'3px 10px'}}>
                      Jugadores: {repDetail.tipoCamisetaJugador}
                    </span>
                  )}
                  {repDetail.tipoCamisetaGolero && (
                    <span style={{fontSize:12,fontWeight:700,background:'#F0F0EC',border:'1px solid #ccc',borderRadius:5,padding:'3px 10px'}}>
                      Goleros: {repDetail.tipoCamisetaGolero}
                    </span>
                  )}
                </div>
              )}
              <div style={{display:'grid',gridTemplateColumns:'40px 1fr 80px 80px',gap:6,marginBottom:4,fontSize:10,fontWeight:700,color:'#8a8a82',background:'#F5F5F0',borderRadius:6,padding:'5px 6px'}}>
                <div>Nº</div><div>NOMBRE</div><div style={{textAlign:'center'}}>CAMISETA</div><div style={{textAlign:'center'}}>SHORT</div>
              </div>
              {(repDetail.jugadores||[]).map((j,i) => {
                const goleroRowBg = j.posicion==='Golero'
                  ? j.tipoCamiseta==='NEGRO'   ? {background:'#d0d0d0',borderBottom:'1px solid #bbb'}
                  : j.tipoCamiseta==='NARANJA'  ? {background:'#FFE5CC',borderBottom:'1px solid #FFB870'}
                  : j.tipoCamiseta==='CREMA'    ? {background:'#FFF8E8',borderBottom:'1px solid #EDE0C0'}
                  : {borderBottom:'1px solid #F5F5F0'}
                  : {borderBottom:'1px solid #F5F5F0'}
                return (
                  <div key={i} style={{display:'grid',gridTemplateColumns:'40px 1fr 80px 80px',gap:6,padding:'6px 6px',fontSize:13,alignItems:'center',...goleroRowBg}}>
                    <div style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#6a6a62'}}>{j.numero||'—'}</div>
                    <div>
                      <div style={{fontWeight:500}}>{j.nombre||'—'}</div>
                      {j.talleCamiseta && <div style={{fontSize:10,color:'#8a8a82',marginTop:1}}>CAM {j.talleCamiseta} · SHORT {j.talleShort}</div>}
                    </div>
                    <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:j.cantCamiseta>0?'#1a1a1a':'#ccc'}}>
                      {j.cantCamiseta>0?j.cantCamiseta:'—'}
                    </div>
                    <div style={{textAlign:'center',fontWeight:700,fontFamily:'IBM Plex Mono,monospace',color:j.cantShort>0?'#1a1a1a':'#ccc'}}>
                      {j.cantShort>0?j.cantShort:'—'}
                    </div>
                  </div>
                )
              })}
              {(() => {
                const totCam = (repDetail.jugadores||[]).reduce((s,j)=>s+(Number(j.cantCamiseta)||0),0)
                const totSht = (repDetail.jugadores||[]).reduce((s,j)=>s+(Number(j.cantShort)||0),0)
                return <div style={{marginTop:10,fontSize:12,color:'#8a8a82',textAlign:'right'}}>
                  {totCam > 0 && <span>{totCam} camiseta{totCam!==1?'s':''}</span>}
                  {totCam > 0 && totSht > 0 && <span style={{margin:'0 6px'}}>·</span>}
                  {totSht > 0 && <span>{totSht} short{totSht!==1?'s':''}</span>}
                </div>
              })()}
              {/* Observaciones */}
              <div style={{marginTop:14,borderTop:'1px solid #F0F0EC',paddingTop:12}}>
                <div style={{display:'flex',alignItems:'center',gap:8,marginBottom:6}}>
                  <span style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em'}}>OBSERVACIONES</span>
                  {repObsEdit === null && <button onClick={()=>setRepObsEdit(repDetail.observaciones||'')} style={{background:'none',border:'none',cursor:'pointer',color:'#8a8a82',fontSize:13,padding:'1px 4px',lineHeight:1}}>✎</button>}
                </div>
                {repObsEdit !== null ? (
                  <div style={{display:'flex',flexDirection:'column',gap:6}}>
                    <textarea className="field-input" rows={3} value={repObsEdit} autoFocus
                      onChange={e=>setRepObsEdit(e.target.value)}
                      onKeyDown={e=>{if(e.key==='Escape')setRepObsEdit(null)}}
                      style={{resize:'vertical',fontFamily:'inherit',fontSize:13,lineHeight:1.5}} />
                    <div style={{display:'flex',gap:6}}>
                      <button className="btn btn-dark" style={{padding:'5px 12px',fontSize:12}} onClick={saveRepObs}>Guardar</button>
                      <button className="btn btn-ghost" style={{padding:'5px 10px',fontSize:12}} onClick={()=>setRepObsEdit(null)}>Cancelar</button>
                    </div>
                  </div>
                ) : (
                  <div style={{fontSize:13,color:repDetail.observaciones?'#1a1a1a':'#aaa',fontStyle:repDetail.observaciones?'normal':'italic',lineHeight:1.5,cursor:'pointer',minHeight:28}}
                    onClick={()=>setRepObsEdit(repDetail.observaciones||'')}>
                    {repDetail.observaciones || 'Sin observaciones — hacer clic para agregar'}
                  </div>
                )}
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={() => { setRepObsEdit(null); setRepDetail(null) }}>Cerrar</button>
              <button className="btn btn-ghost" style={{border:'1px solid #2d6a4f',color:'#2d6a4f'}} onClick={() => exportRepToExcel(repDetail)}>↓ Excel</button>
              <button className="btn btn-dark" onClick={() => openRepEdit(repDetail)}>Editar</button>
              <button style={{padding:'8px 16px',borderRadius:7,border:'1px solid #C2473D',background:'#FBEAE8',color:'#C2473D',fontWeight:700,cursor:'pointer'}}
                onClick={() => { if(window.confirm('¿Eliminar esta reposición?')) deleteReposicion(repDetail.id) }}>Eliminar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Detalle de descuentos por jugador */}
      {rankingDetalle && (() => {
        const nombre = rankingDetalle
        const jug = (db.plantel||[]).find(j => j.nombre?.trim().toLowerCase() === nombre.toLowerCase())
        const filas = (db.reposiciones||[]).flatMap(r => {
          const j = (r.jugadores||[]).find(jj => jj.nombre?.trim().toLowerCase() === nombre.toLowerCase())
          if (!j) return []
          const cam = getDescCam(j)
          const sht = getDescSht(j)
          if (cam === 0 && sht === 0) return []
          return [{label: r.concepto||'Sin nombre', fecha: r.fecha||'', torneo: r.torneo||'', cam, sht, monto: cam*PRECIO_CAMISETA + sht*PRECIO_SHORT}]
        })
        const totCam = filas.reduce((s,f)=>s+f.cam,0)
        const totSht = filas.reduce((s,f)=>s+f.sht,0)
        const totMonto = filas.reduce((s,f)=>s+f.monto,0)
        const extrasJug = (db.descExtras||[]).filter(e => e.jugadorNombre?.trim().toLowerCase() === nombre.toLowerCase())
        const totExtrasItems = extrasJug.reduce((s,e) => s + e.precio*(e.cantidad||1), 0)
        return (
          <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.5)',zIndex:1100,display:'flex',alignItems:'center',justifyContent:'center'}} onClick={()=>setRankingDetalle(null)}>
            <div style={{background:'#fff',borderRadius:12,padding:28,minWidth:360,maxWidth:500,boxShadow:'0 8px 32px rgba(0,0,0,0.18)',maxHeight:'80vh',display:'flex',flexDirection:'column'}} onClick={e=>e.stopPropagation()}>
              <div style={{display:'flex',alignItems:'baseline',gap:10,marginBottom:4}}>
                {jug?.numero && <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:22,color:'#121212'}}>{jug.numero}</span>}
                <span style={{fontWeight:700,fontSize:16,textTransform:'uppercase'}}>{nombre}</span>
              </div>
              <div style={{fontSize:12,color:'#999',marginBottom:16}}>{jug?.posicion||''}</div>
              <div style={{overflowY:'auto',flex:1}}>
                <table style={{width:'100%',borderCollapse:'collapse',tableLayout:'fixed'}}>
                  <colgroup>
                    <col style={{width:'auto'}}/>
                    <col style={{width:52}}/>
                    <col style={{width:52}}/>
                    {!hideMoney && <col style={{width:80}}/>}
                  </colgroup>
                  <thead>
                    <tr style={{borderBottom:'2px solid #ECECE8'}}>
                      <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'left'}}>REPOSICIÓN</th>
                      <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'center'}}>CAM</th>
                      <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'center'}}>SHO</th>
                      {!hideMoney && <th style={{padding:'0 0 6px',fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',textAlign:'right'}}>MONTO</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {filas.length === 0
                      ? <tr><td colSpan={hideMoney?3:4} style={{color:'#999',fontSize:13,padding:'20px 0',textAlign:'center'}}>Sin registros</td></tr>
                      : filas.map((f,i) => (
                        <tr key={i} style={{borderBottom:'1px solid #ECECE8'}}>
                          <td style={{padding:'7px 8px 7px 0',verticalAlign:'middle'}}>
                            {f.fecha && <div style={{fontSize:11,fontWeight:700,color:'#121212',marginBottom:1}}>{f.fecha}</div>}
                            <div style={{fontWeight:500,fontSize:12,textTransform:'uppercase',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',color:'#555'}}>{f.label}{f.torneo ? ` · ${f.torneo}` : ''}</div>
                          </td>
                          <td style={{padding:'7px 4px',textAlign:'center',fontWeight:700,fontSize:13,verticalAlign:'middle'}}>{f.cam}</td>
                          <td style={{padding:'7px 4px',textAlign:'center',fontWeight:700,fontSize:13,verticalAlign:'middle'}}>{f.sht}</td>
                          {!hideMoney && <td style={{padding:'7px 0 7px 4px',fontFamily:'IBM Plex Mono,monospace',fontSize:12,fontWeight:600,textAlign:'right',whiteSpace:'nowrap',verticalAlign:'middle'}}>$ {f.monto.toLocaleString('es-UY')}</td>}
                        </tr>
                      ))
                    }
                  </tbody>
                  <tfoot>
                    <tr style={{borderTop:'2px solid #121212'}}>
                      <td style={{padding:'8px 8px 0 0',fontWeight:700,fontSize:12}}>TOTAL</td>
                      <td style={{padding:'8px 4px 0',textAlign:'center'}}><span style={{fontWeight:700,fontSize:14,background:'#f2cb12',borderRadius:20,padding:'2px 6px'}}>{totCam}</span></td>
                      <td style={{padding:'8px 4px 0',textAlign:'center'}}><span style={{fontWeight:700,fontSize:14,background:'#f2cb12',borderRadius:20,padding:'2px 6px'}}>{totSht}</span></td>
                      {!hideMoney && <td style={{padding:'8px 0 0 4px',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,textAlign:'right',whiteSpace:'nowrap'}}>$ {totMonto.toLocaleString('es-UY')}</td>}
                    </tr>
                  </tfoot>
                </table>
              </div>
              {extrasJug.length > 0 && (<>
                <div style={{fontSize:10,fontWeight:700,color:'#999',letterSpacing:'.04em',paddingTop:12,paddingBottom:4,borderBottom:'2px solid #ECECE8',marginTop:8}}>DESCUENTOS EXTRA</div>
                <div style={{overflowY:'auto',maxHeight:160}}>
                  {extrasJug.map((e,i) => (
                    <div key={i} style={{display:'grid',gridTemplateColumns:hideMoney?'1fr':'1fr auto',gap:'0 10px',alignItems:'center',padding:'6px 0',borderBottom:'1px solid #ECECE8'}}>
                      <div>
                        {e.fecha && <div style={{fontSize:11,fontWeight:700,color:'#121212',marginBottom:1}}>{e.fecha}</div>}
                        <div style={{fontWeight:500,fontSize:12,color:'#555',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{e.articulo}{(e.cantidad||1)>1?` × ${e.cantidad}`:''}</div>
                      </div>
                      {!hideMoney && <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:12,fontWeight:600,textAlign:'right',whiteSpace:'nowrap'}}>$ {(e.precio*(e.cantidad||1)).toLocaleString('es-UY')}</span>}
                    </div>
                  ))}
                </div>
                {!hideMoney && <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'8px 0 0',borderTop:'2px solid #121212',marginTop:4}}>
                  <span style={{fontWeight:700,fontSize:12}}>TOTAL EXTRAS</span>
                  <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,whiteSpace:'nowrap'}}>$ {totExtrasItems.toLocaleString('es-UY')}</span>
                </div>}
              </>)}
              <button onClick={()=>setRankingDetalle(null)} style={{marginTop:16,width:'100%',padding:'9px 0',border:'1px solid #D0D0CC',borderRadius:8,background:'#fff',cursor:'pointer',fontSize:13,color:'#666'}}>Cerrar</button>
            </div>
          </div>
        )
      })()}

      {/* Modal: Reparar nombre en ranking */}
      {repararRanking && (() => {
        const nombreViejo = repararRanking
        return (
          <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.5)',zIndex:1000,display:'flex',alignItems:'center',justifyContent:'center'}} onClick={()=>setRepararRanking(null)}>
            <div style={{background:'#fff',borderRadius:12,padding:28,minWidth:340,maxWidth:440,boxShadow:'0 8px 32px rgba(0,0,0,0.18)'}} onClick={e=>e.stopPropagation()}>
              <div style={{fontWeight:700,fontSize:15,marginBottom:4}}>Reparar nombre en ranking</div>
              <div style={{fontSize:13,color:'#666',marginBottom:16}}>
                El nombre <strong style={{color:'#EA580C',textTransform:'uppercase'}}>{nombreViejo}</strong> no existe en el plantel actual. Seleccioná el jugador correcto para actualizar todas las reposiciones.
              </div>
              <div style={{display:'flex',flexDirection:'column',gap:6,maxHeight:300,overflowY:'auto'}}>
                {(db.plantel||[]).filter(j=>j.nombre?.trim().toLowerCase()!=='libre').sort((a,b)=>(a.numero||0)-(b.numero||0)).map(j=>(
                  <button key={j.id} onClick={()=>{
                    const newNombre = j.nombre.trim()
                    setDb(s=>({
                      ...s,
                      reposiciones:(s.reposiciones||[]).map(r=>({
                        ...r,
                        jugadores:(r.jugadores||[]).map(jug=>
                          jug.nombre?.trim().toLowerCase()===nombreViejo.toLowerCase() ? {...jug, nombre:newNombre} : jug
                        )
                      }))
                    }))
                    setRepararRanking(null)
                    showToast(`Nombre actualizado a "${newNombre}" en todas las reposiciones.`)
                  }} style={{display:'flex',alignItems:'center',gap:10,padding:'8px 12px',border:'1px solid #ECECE8',borderRadius:8,background:'#fff',cursor:'pointer',textAlign:'left',fontSize:13}}>
                    <span style={{width:28,fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212',textAlign:'right',flexShrink:0}}>{j.numero||'—'}</span>
                    <span style={{fontWeight:600,textTransform:'uppercase'}}>{j.nombre}</span>
                    <span style={{marginLeft:'auto',fontSize:11,color:'#999',textTransform:'uppercase'}}>{j.posicion}</span>
                  </button>
                ))}
              </div>
              <button onClick={()=>setRepararRanking(null)} style={{marginTop:16,width:'100%',padding:'9px 0',border:'1px solid #D0D0CC',borderRadius:8,background:'#fff',cursor:'pointer',fontSize:13,color:'#666'}}>Cancelar</button>
            </div>
          </div>
        )
      })()}

      {/* Modal: Jugadores por talle */}
      {talleDetalle && (() => {
        const esCam = talleDetalle.campo === 'talleCamiseta'
        const lista = (db.plantel||[])
          .filter(j => j.nombre.trim().toLowerCase() !== 'libre' && j[talleDetalle.campo] === talleDetalle.talle)
          .sort((a,b) => (Number(a.numero)||0) - (Number(b.numero)||0))
        return (
          <div className="modal-backdrop" onClick={() => setTalleDetalle(null)}>
            <div className="modal" onClick={e => e.stopPropagation()} style={{maxWidth:380,width:'96%'}}>
              <div className="modal-header">
                <div className="modal-title">{esCam ? 'Camiseta' : 'Short'} talle {talleDetalle.talle}</div>
                <button className="modal-close" onClick={() => setTalleDetalle(null)}>×</button>
              </div>
              <div className="modal-body" style={{padding:0}}>
                {lista.map(j => (
                  <div key={j.id} style={{display:'flex',alignItems:'center',gap:12,padding:'10px 20px',borderBottom:'1px solid #ECECE8',
                    background: j.posicion === 'Golero' ? '#A5D6A7' : undefined}}>
                    <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,fontSize:13,width:28,flexShrink:0}}>{j.numero||'—'}</span>
                    <span style={{fontWeight:700,fontSize:14,textTransform:'uppercase'}}>{j.nombre}</span>
                    <span style={{marginLeft:'auto',fontSize:11,color:'#8a8a82'}}>{j.posicion||'Jugador'}</span>
                  </div>
                ))}
                {lista.length === 0 && <div style={{padding:24,textAlign:'center',color:'#8a8a82'}}>Sin jugadores.</div>}
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => setTalleDetalle(null)}>Cerrar</button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Desglose unidades en stock por categoría */}
      {showUnidadesDesglose && (
        <div className="modal-backdrop" onClick={()=>setShowUnidadesDesglose(false)}>
          <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:380,width:'96%'}}>
            <div className="modal-header">
              <div className="modal-title">Unidades en stock por categoría</div>
              <button className="modal-close" onClick={()=>setShowUnidadesDesglose(false)}>×</button>
            </div>
            <div className="modal-body">
              {[['Entrenamiento', kpis.entrenamiento], ['Juego', kpis.juego], ['Casual', kpis.casual]].map(([cat, qty]) => (
                <div key={cat} style={{display:'flex',justifyContent:'space-between',alignItems:'center',
                  padding:'12px 16px',borderRadius:8,marginBottom:8,background:'#f2cb12',cursor:'pointer'}}
                  onClick={()=>{ setCat(cat); setView('inventario'); setShowUnidadesDesglose(false) }}>
                  <span style={{fontWeight:700,fontSize:14}}>PRENDAS DE {cat.toUpperCase()}</span>
                  <span style={{fontFamily:'Oswald,sans-serif',fontSize:26}}>{qty}</span>
                </div>
              ))}
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={()=>setShowUnidadesDesglose(false)}>Cerrar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Desglose camisetas/shorts enviados por tipo */}
      {repDesglose && (() => {
        const esCam = repDesglose === 'camisetas'
        const titulo = esCam ? 'Camisetas enviadas por tipo' : 'Shorts enviados por tipo'
        const desglose = {}
        ;(db.reposiciones||[]).forEach(r => {
          ;(r.jugadores||[]).forEach(j => {
            const tipo = j.tipoCamiseta || '(sin tipo)'
            const qty = esCam ? (Number(j.cantCamiseta)||0) : (Number(j.cantShort)||0)
            if (qty > 0) desglose[tipo] = (desglose[tipo]||0) + qty
          })
        })
        const filas = Object.entries(desglose).sort((a,b)=>b[1]-a[1])
        const totalGeneral = filas.reduce((s,[,v])=>s+v,0)
        const jugTipos = [...REP_TIPOS_JUGADOR]
        const golTipos = [...REP_TIPOS_GOLERO]
        const filasJug = filas.filter(([t])=>jugTipos.includes(t))
        const filasGol = filas.filter(([t])=>golTipos.includes(t))
        const filasOtros = filas.filter(([t])=>!jugTipos.includes(t)&&!golTipos.includes(t))
        const TIPO_COLORS = {
          'TRADICIONAL': {bg:'repeating-linear-gradient(45deg,#f2cb12,#f2cb12 28px,#121212 28px,#121212 56px)', color:'#fff', badge:true},
          'AMARILLA':    {bg:'#f2cb12', color:'#121212'},
          'VERDE':       {bg:'#2d6a4f', color:'#fff'},
          'NEGRO':       {bg:'#2a2a2a', color:'#fff'},
          'NARANJA':     {bg:'#EA580C', color:'#121212'},
          'CREMA':       {bg:'#F5ECD7', color:'#121212'},
        }
        const renderFila = ([tipo, qty]) => {
          const c = TIPO_COLORS[tipo] || {bg:'#F5F5F0', color:'#121212'}
          return (
            <div key={tipo} style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'10px 16px',borderRadius:8,marginBottom:6,background:c.bg}}>
              {c.badge
                ? <span style={{fontWeight:700,fontSize:13,color:'#fff',background:'#121212',padding:'3px 10px',borderRadius:20}}>{tipo}</span>
                : <span style={{fontWeight:700,fontSize:14,color:c.color}}>{tipo}</span>
              }
              {c.badge
                ? <span style={{fontFamily:'Oswald,sans-serif',fontSize:22,color:'#121212',background:'#f2cb12',padding:'2px 14px',borderRadius:20}}>{qty}</span>
                : <span style={{fontFamily:'Oswald,sans-serif',fontSize:22,color:c.color}}>{qty}</span>
              }
            </div>
          )
        }
        return (
          <div className="modal-backdrop" onClick={()=>setRepDesglose(null)}>
            <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:400,width:'96%'}}>
              <div className="modal-header">
                <div className="modal-title">{titulo}</div>
                <button className="modal-close" onClick={()=>setRepDesglose(null)}>×</button>
              </div>
              <div className="modal-body">
                {filasJug.length > 0 && <>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginBottom:4}}>JUGADORES</div>
                  {filasJug.map(renderFila)}
                </>}
                {filasGol.length > 0 && <>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginTop:16,marginBottom:4}}>GOLEROS</div>
                  {filasGol.map(renderFila)}
                </>}
                {filasOtros.length > 0 && <>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginTop:16,marginBottom:4}}>OTROS</div>
                  {filasOtros.map(renderFila)}
                </>}
                {filas.length === 0 && <div style={{textAlign:'center',color:'#8a8a82',padding:'24px 0'}}>Sin datos.</div>}
                <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginTop:16,paddingTop:12,borderTop:'2px solid #121212'}}>
                  <span style={{fontWeight:700,fontSize:13}}>TOTAL</span>
                  <span style={{fontFamily:'Oswald,sans-serif',fontSize:26}}>{totalGeneral}</span>
                </div>
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={()=>setRepDesglose(null)}>Cerrar</button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Descuento adicional (admin) */}
      {descExtraModal && (
        <div className="modal-backdrop" onClick={()=>setDescExtraModal(false)}>
          <div className="modal modal-sm" onClick={e=>e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">{descExtraForm.id?'Editar descuento':'Descuento adicional'}</div>
              <button className="modal-close" onClick={()=>setDescExtraModal(false)}>×</button>
            </div>
            <div className="modal-body">
              <div className="form-group">
                <label className="field-label">Fecha</label>
                <input className="field-input" type="text" placeholder={today()} value={descExtraForm.fecha} onChange={e=>setDescExtraForm(p=>({...p,fecha:e.target.value}))} />
              </div>
              <div className="form-group">
                <label className="field-label">Del plantel</label>
                <select className="field-input" value={descExtraForm.jugadorLibre?'':descExtraForm.jugadorNombre}
                  disabled={!!descExtraForm.jugadorLibre}
                  style={descExtraForm.jugadorLibre?{background:'#F5F5F0',color:'#b0b0a8',cursor:'not-allowed'}:{}}
                  onChange={e=>{const j=(db.plantel||[]).find(p=>p.nombre===e.target.value);setDescExtraForm(p=>({...p,jugadorNombre:e.target.value,jugadorNumero:j?.numero||'',jugadorLibre:false}))}}>
                  <option value="">Seleccionar jugador…</option>
                  {(db.plantel||[]).filter(j=>j.nombre?.trim().toLowerCase()!=='libre').sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0)).map(j=>(<option key={j.id} value={j.nombre}>{j.numero} — {j.nombre}</option>))}
                </select>
              </div>
              <div style={{textAlign:'center',fontSize:11,color:'#b0b0a8',margin:'-4px 0 4px',letterSpacing:'.04em'}}>— O —</div>
              <div className="form-group">
                <label className="field-label">Nombre libre</label>
                <input className="field-input" type="text" placeholder="Nombre de la persona…"
                  value={descExtraForm.jugadorLibre||''}
                  disabled={!!(descExtraForm.jugadorNombre&&!descExtraForm.jugadorLibre)}
                  style={(descExtraForm.jugadorNombre&&!descExtraForm.jugadorLibre)?{background:'#F5F5F0',color:'#b0b0a8',cursor:'not-allowed'}:{}}
                  onChange={e=>setDescExtraForm(p=>({...p,jugadorLibre:e.target.value,jugadorNombre:e.target.value,jugadorNumero:''}))} />
              </div>
              {descExtraForm.id ? (<>
                <div className="form-group">
                  <label className="field-label">Prenda</label>
                  <select className="field-input" value={descExtraForm.articulo} onChange={e=>{const p=EXTRAS_PRENDAS.find(p=>p.nombre===e.target.value);setDescExtraForm(f=>({...f,articulo:e.target.value,precio:p?.precio||0}))}}>
                    <option value="">Seleccionar prenda…</option>
                    {EXTRAS_PRENDAS.map(p=>(<option key={p.nombre} value={p.nombre}>{p.nombre}</option>))}
                  </select>
                </div>
                <div style={{display:'flex',gap:12}}>
                  <div className="form-group" style={{flex:1}}>
                    <label className="field-label">Precio unitario</label>
                    <input className="field-input mono" type="number" value={descExtraForm.precio} readOnly style={{background:'#F5F5F0',color:'#5a5a52'}} />
                  </div>
                  <div className="form-group" style={{width:80}}>
                    <label className="field-label">Cant.</label>
                    <input className="field-input mono" type="number" min="1" value={descExtraForm.cantidad} onChange={e=>setDescExtraForm(p=>({...p,cantidad:Math.max(1,parseInt(e.target.value)||1)}))} style={{textAlign:'center'}} />
                  </div>
                </div>
                <div className="form-group" style={{marginTop:4}}>
                  <label className="field-label">Estampados ($)</label>
                  <input className="field-input mono" type="number" min="0" placeholder="0" value={descExtraForm.estampado||''} onChange={e=>setDescExtraForm(p=>({...p,estampado:parseFloat(e.target.value)||0}))} />
                </div>
                {!hideMoney && descExtraForm.precio>0 && (
                  <div style={{textAlign:'right',fontWeight:700,fontSize:14,fontFamily:'IBM Plex Mono,monospace',color:'#121212'}}>
                    Total: $ {(descExtraForm.precio*(descExtraForm.cantidad||1)+(descExtraForm.estampado||0)).toLocaleString('es-UY')}
                  </div>
                )}
              </>) : (<>
                <div style={{borderTop:'1px solid #ECECE8',marginTop:4,paddingTop:12}}>
                  <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>PRENDAS</div>
                  {(descExtraForm.prendas||[]).map((pr,i)=>(
                    <div key={i} style={{marginBottom:8}}>
                      <div style={{display:'flex',gap:8,alignItems:'center'}}>
                        <select style={{flex:1,padding:'6px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                          value={pr.articulo}
                          onChange={e=>{const found=EXTRAS_PRENDAS.find(p=>p.nombre===e.target.value);setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,articulo:e.target.value,precio:found?.precio||0}:p)}))}}>
                          <option value="">Seleccionar prenda…</option>
                          {EXTRAS_PRENDAS.map(p=>(<option key={p.nombre} value={p.nombre}>{p.nombre}</option>))}
                        </select>
                        <input style={{width:52,padding:'6px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,textAlign:'center'}}
                          type="number" min="1" value={pr.cantidad}
                          onChange={e=>setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,cantidad:Math.max(1,parseInt(e.target.value)||1)}:p)}))} />
                        {(descExtraForm.prendas||[]).length>1 && (
                          <button onClick={()=>setDescExtraForm(f=>({...f,prendas:f.prendas.filter((_,j)=>j!==i)}))}
                            style={{background:'none',border:'none',cursor:'pointer',color:'#c0392b',fontSize:18,lineHeight:1,padding:'0 4px',flexShrink:0}}>×</button>
                        )}
                      </div>
                      <div style={{display:'flex',alignItems:'center',gap:6,marginTop:4}}>
                        <span style={{fontSize:11,color:'#8a8a82',whiteSpace:'nowrap'}}>Estampados $</span>
                        <input style={{width:90,padding:'4px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,fontFamily:'IBM Plex Mono,monospace'}}
                          type="number" min="0" placeholder="0" value={pr.estampado||''}
                          onChange={e=>setDescExtraForm(f=>({...f,prendas:f.prendas.map((p,j)=>j===i?{...p,estampado:parseFloat(e.target.value)||0}:p)}))} />
                      </div>
                    </div>
                  ))}
                  <button onClick={()=>setDescExtraForm(f=>({...f,prendas:[...(f.prendas||[]),{articulo:'',precio:0,cantidad:1,estampado:0}]}))}
                    style={{fontSize:12,color:'#5a5a52',background:'none',border:'1px dashed #ccc',borderRadius:6,padding:'5px 12px',cursor:'pointer',width:'100%',marginTop:2}}>
                    + Agregar prenda
                  </button>
                </div>
                {!hideMoney && (descExtraForm.prendas||[]).some(p=>p.precio>0) && (
                  <div style={{textAlign:'right',fontWeight:700,fontSize:14,fontFamily:'IBM Plex Mono,monospace',color:'#121212',marginTop:10}}>
                    Total: $ {(descExtraForm.prendas||[]).reduce((s,p)=>s+p.precio*(p.cantidad||1)+(p.estampado||0),0).toLocaleString('es-UY')}
                  </div>
                )}
              </>)}
              <div className="form-group" style={{marginTop:8}}>
                <label className="field-label">Observaciones</label>
                <textarea className="field-input" rows={2} placeholder="Opcional…" value={descExtraForm.observaciones||''} onChange={e=>setDescExtraForm(p=>({...p,observaciones:e.target.value}))} style={{resize:'vertical',fontFamily:'inherit',fontSize:13}} />
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={()=>setDescExtraModal(false)}>Cancelar</button>
              <button className="btn btn-dark" onClick={saveDescExtra}>Guardar</button>
            </div>
          </div>
        </div>
      )}
      {/* Modal: Resumen entregas por jugador por mes */}
      {repResumen && (() => {
        const MESES_ES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
        const repsValidas = db.reposiciones||[]

        // Agrupar por mes (clave MM/YYYY)
        const mesesMap = {}
        repsValidas.forEach(r => {
          const key = cicloKey(r.fechaPartido||r.fecha||'') || '?'
          if (!mesesMap[key]) mesesMap[key] = []
          mesesMap[key].push(r)
        })
        const mesActualKeyMod = cicloKey(today())
        if (!mesesMap[mesActualKeyMod]) mesesMap[mesActualKeyMod] = []
        const mesesOrdenados = Object.keys(mesesMap).sort((a,b)=>{
          const [ma,ya] = a.split('/').map(Number)
          const [mb,yb] = b.split('/').map(Number)
          return ya!==yb ? ya-yb : ma-mb
        })
        const mesMostradoAdmin = (resumenMesSel && mesesMap[resumenMesSel]) ? resumenMesSel : (mesesMap[mesActualKeyMod] ? mesActualKeyMod : mesesOrdenados[mesesOrdenados.length-1])

        const calcMesAdmin = mesKey => {
          const repsDelMes = mesesMap[mesKey] || []
          const extrasDelMes = (db.descExtras||[]).filter(e => cicloKey(e.fecha)===mesKey)
          const jugMapMes = {}
          ;(db.plantel||[]).filter(p=>p.nombre?.trim().toLowerCase()!=='libre').forEach(p => {
            jugMapMes[p.nombre.trim()] = {numero:p.numero||'—', nombre:p.nombre.trim()}
          })
          repsDelMes.forEach(r => (r.jugadores||[]).forEach(j => {
            if (!jugMapMes[j.nombre]) jugMapMes[j.nombre] = {numero:j.numero||'—', nombre:j.nombre}
          }))
          extrasDelMes.forEach(e => { if (!jugMapMes[e.jugadorNombre]) jugMapMes[e.jugadorNombre] = {numero:e.jugadorNumero||'—', nombre:e.jugadorNombre} })
          const jugsMes = Object.values(jugMapMes).sort((a,b)=>(Number(a.numero)||0)-(Number(b.numero)||0))
          const getCam = nombre => repsDelMes.reduce((acc,r)=>{const j=(r.jugadores||[]).find(x=>x.nombre===nombre);if(!j)return acc;const dc=j.descuentoCamiseta!==undefined?j.descuentoCamiseta!==false:j.descuento!==false;return acc+(dc?Number(j.cantCamiseta)||0:0)},0)
          const getSht = nombre => repsDelMes.reduce((acc,r)=>{const j=(r.jugadores||[]).find(x=>x.nombre===nombre);if(!j)return acc;const ds=j.descuentoShort!==undefined?j.descuentoShort!==false:j.descuento!==false;return acc+(ds?Number(j.cantShort)||0:0)},0)
          const getExtras = nombre => extrasDelMes.filter(e=>e.jugadorNombre===nombre).reduce((acc,e)=>acc+e.precio*(e.cantidad||1),0)
          const filas = jugsMes.map(j=>({...j,cam:getCam(j.nombre),sht:getSht(j.nombre),extras:getExtras(j.nombre)})).map(f=>({...f,desc:f.cam*PRECIO_DESC_CAMISETA+f.sht*PRECIO_DESC_SHORT+f.extras}))
          const totCam = filas.reduce((s,f)=>s+f.cam,0)
          const totSht = filas.reduce((s,f)=>s+f.sht,0)
          const totExtras = filas.reduce((s,f)=>s+f.extras,0)
          const totDesc = filas.reduce((s,f)=>s+f.desc,0)
          return {filas, totCam, totSht, totExtras, totDesc}
        }

        const {filas: filasAdmin, totCam: totCamAdmin, totSht: totShtAdmin, totExtras: totExtrasAdmin, totDesc: totDescAdmin} = mesMostradoAdmin ? calcMesAdmin(mesMostradoAdmin) : {filas:[],totCam:0,totSht:0,totExtras:0,totDesc:0}
        const mesNombreMod = mesMostradoAdmin ? cicloLabel(mesMostradoAdmin) : ''

        const datosPorMes = mesesOrdenados.map(mesKey => {
          const mesNombre = cicloLabel(mesKey)
          const {filas, totCam, totSht, totExtras, totDesc} = calcMesAdmin(mesKey)
          return {mesKey, mesNombre, filas, totCam, totSht, totExtras, totDesc}
        })

        const exportResumenExcel = async () => {
          const wb = new ExcelJS.Workbook()
          const YELLOW   = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}}
          const GRAY_H   = {type:'pattern',pattern:'solid',fgColor:{argb:'FFD9D9D9'}}
          const DARK     = {type:'pattern',pattern:'solid',fgColor:{argb:'FF121212'}}
          const FILL_WHT = {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFFFFF'}}
          const FILL_ALT = {type:'pattern',pattern:'solid',fgColor:{argb:'FFF9F9F7'}}
          const FILL_DESC= {type:'pattern',pattern:'solid',fgColor:{argb:'FFFFF2CC'}}
          const MONEY_FMT = '"$" #,##0'
          const F_BOLD   = {name:'Calibri',size:10,bold:true}
          const F_NORM   = {name:'Calibri',size:10}
          const F_WITE   = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFFFFF'}}
          const F_YWHI   = {name:'Calibri',size:10,bold:true,color:{argb:'FFFFD966'}}
          const CENTER   = {horizontal:'center',vertical:'middle'}
          const LEFT     = {horizontal:'left',vertical:'middle'}
          const BORDER   = {left:{style:'thin'},right:{style:'thin'},top:{style:'thin'},bottom:{style:'thin'}}
          const s = (cell,fill,font,align) => { cell.fill=fill; cell.font=font; cell.alignment=align||CENTER; cell.border=BORDER }
          ;[{mesKey:mesMostradoAdmin,mesNombre:mesNombreMod,filas:filasAdmin}].forEach(({mesKey, mesNombre, filas}) => {
            const hasDesc = rep => (rep.jugadores||[]).some(j => getDescCam(j) > 0 || getDescSht(j) > 0)
            const reps = (mesesMap[mesKey]||[]).filter(hasDesc).sort((a,b)=>{
              const toD = str => { const p=(str||'').split('/'); return p.length===3?new Date(`${p[2]}-${p[1].padStart(2,'0')}-${p[0].padStart(2,'0')}`):new Date(0) }
              return toD(a.fechaPartido||a.fecha)-toD(b.fechaPartido||b.fecha)
            })
            const nombreHoja = mesNombre.replace(/[\\/:*?"<>|[\]]/g,'-').slice(0,31)||'Mes'
            const ws = wb.addWorksheet(nombreHoja)
            const totalCols = 2 + reps.length*2 + 2
            ws.columns = [{width:7},{width:24},...reps.flatMap(()=>[{width:11},{width:9}]),{width:12},{width:13}]
            // Fila 1: título mes
            ws.mergeCells(1,1,1,totalCols)
            const tCell=ws.getCell(1,1); tCell.value=mesNombre.toUpperCase(); s(tCell,DARK,F_YWHI)
            ws.getRow(1).height=20
            // Cabeceras fusionadas: JUGADOR (A2:B4), EXTRAS (K2:K4), DESCUENTO TOTAL (L2:L4)
            ws.mergeCells(2,1,4,2)
            const jugCell=ws.getCell(2,1); jugCell.value='JUGADOR'; s(jugCell,YELLOW,F_BOLD,LEFT)
            ws.mergeCells(2,totalCols-1,4,totalCols-1)
            const extCell=ws.getCell(2,totalCols-1); extCell.value='EXTRAS'; s(extCell,YELLOW,F_BOLD)
            ws.mergeCells(2,totalCols,4,totalCols)
            const dHCell=ws.getCell(2,totalCols); dHCell.value='DESCUENTO TOTAL'; s(dHCell,YELLOW,F_BOLD); dHCell.alignment={horizontal:'center',vertical:'middle',wrapText:true}
            // Fila 2: fechas (por partido)
            reps.forEach((rep,i)=>{
              const col=3+i*2
              ws.mergeCells(2,col,2,col+1)
              const c=ws.getCell(2,col); c.value=rep.fechaPartido||rep.fecha||'—'; s(c,YELLOW,F_BOLD)
            })
            ws.getRow(2).height=18
            // Fila 3: rivales (por partido)
            reps.forEach((rep,i)=>{
              const col=3+i*2
              ws.mergeCells(3,col,3,col+1)
              const rival=(rep.concepto||'').replace(/^Reposici[oó]n\.?\s*(vs\.?\s*)?/i,'').trim()||rep.torneo||'—'
              const c=ws.getCell(3,col); c.value=rival; s(c,YELLOW,F_BOLD)
            })
            ws.getRow(3).height=18
            // Fila 4: CAMISETA/SHORT (por partido)
            reps.forEach((_,i)=>{
              ;['CAMISETA','SHORT'].forEach((h,j)=>{ const c=ws.getCell(4,3+i*2+j); c.value=h; s(c,YELLOW,F_BOLD) })
            })
            ws.getRow(4).height=18
            // Solo jugadores con descuentos reales
            const filasExcel=filas.filter(f=>f.desc>0)
            filasExcel.forEach((f,rowIdx)=>{
              const r=ws.getRow(rowIdx+5); r.height=16
              const fill=rowIdx%2===0?FILL_WHT:FILL_ALT
              const c1=r.getCell(1); c1.value=f.numero||'—'; s(c1,fill,F_NORM)
              const c2=r.getCell(2); c2.value=f.nombre; s(c2,fill,F_NORM,LEFT)
              reps.forEach((rep,i)=>{
                const jj=(rep.jugadores||[]).find(x=>x.nombre===f.nombre)
                const cam=jj?getDescCam(jj):0
                const sht=jj?getDescSht(jj):0
                const cCam=r.getCell(3+i*2); cCam.value=cam||''; s(cCam,fill,F_NORM)
                const cSht=r.getCell(4+i*2); cSht.value=sht||''; s(cSht,fill,F_NORM)
              })
              const cExt=r.getCell(totalCols-1); cExt.value=f.extras||0; cExt.numFmt=MONEY_FMT; s(cExt,fill,F_NORM)
              const cDesc=r.getCell(totalCols); cDesc.value=f.desc||0; cDesc.numFmt=MONEY_FMT; s(cDesc,FILL_DESC,F_BOLD)
            })
            // Total
            const totN=filasExcel.length+5
            ws.mergeCells(totN,1,totN,totalCols-1)
            const tR=ws.getRow(totN); tR.height=20
            const tcell=tR.getCell(1); tcell.value='TOTAL DESCUENTOS'; s(tcell,DARK,F_YWHI)
            const tDesc=filasExcel.reduce((sum,f)=>sum+f.desc,0)
            const tdCell=tR.getCell(totalCols); tdCell.value=tDesc; tdCell.numFmt=MONEY_FMT; s(tdCell,DARK,F_YWHI)
          })
          const buf = await wb.xlsx.writeBuffer()
          const blob = new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
          const url = URL.createObjectURL(blob)
          const a = document.createElement('a'); a.href=url; a.download=`Descuentos ${mesNombreMod.replace(/\s+\d{4}$/,'').replace(/\s*-\s*/,'-')}.xlsx`; a.click()
          URL.revokeObjectURL(url)
        }

        return (
          <div className="modal-backdrop" onClick={()=>setRepResumen(null)}>
            <div className="modal" onClick={e=>e.stopPropagation()} style={{maxWidth:580,width:'96%'}}>
              <div className="modal-header">
                <div className="modal-title">Descuentos — {mesNombreMod}</div>
                <button className="modal-close" onClick={()=>setRepResumen(null)}>×</button>
              </div>
              <div className="modal-body" style={{padding:0}}>
                {mesesOrdenados.length === 0
                  ? <div style={{padding:32,textAlign:'center',color:'#888',fontSize:14}}>Sin datos</div>
                  : <>
                    {mesesOrdenados.length > 1 && (
                      <div style={{display:'flex',gap:6,flexWrap:'wrap',padding:'10px 16px',borderBottom:'1px solid #ECECE8',background:'#F8F8F4'}}>
                        {mesesOrdenados.map(key => {
                          const label = cicloLabel(key)
                          const activo = key === mesMostradoAdmin
                          return (
                            <button key={key} onClick={e=>{e.stopPropagation();setResumenMesSel(key)}}
                              style={{padding:'5px 12px',borderRadius:20,border:'1.5px solid',fontSize:12,fontWeight:700,cursor:'pointer',
                                borderColor:activo?'#121212':'#D0D0CC',
                                background:activo?'#121212':'#fff',
                                color:activo?'#f2cb12':'#5a5a52'}}>
                              {label}
                            </button>
                          )
                        })}
                      </div>
                    )}
                    <div style={{maxHeight:'55vh',overflowY:'auto'}}>
                      <table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}>
                        <thead>
                          <tr style={{background:'#2a2a2a',color:'#f2cb12'}}>
                            <th style={{padding:'6px 12px',textAlign:'left',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>JUGADOR</th>
                            <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>CAMISETAS</th>
                            <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>SHORTS</th>
                            {!hideMoney && <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>EXTRAS</th>}
                            {!hideMoney && <th style={{padding:'6px 14px',textAlign:'center',fontWeight:600,fontSize:11,letterSpacing:'.04em'}}>DESCUENTO</th>}
                          </tr>
                        </thead>
                        <tbody>
                          {filasAdmin.length === 0
                            ? <tr><td colSpan={hideMoney?3:5} style={{padding:'28px 0',textAlign:'center',color:'#8a8a82',fontSize:13}}>Sin descuentos este mes.</td></tr>
                            : filasAdmin.map((f,i)=>(
                              <tr key={i} style={{borderBottom:'1px solid #F0F0EC',background:i%2===0?'#fff':'#FAFAF8'}}>
                                <td style={{padding:'7px 12px',fontWeight:500,whiteSpace:'nowrap',cursor:'pointer'}} onClick={()=>setRankingDetalle(f.nombre)}>
                                  <span style={{fontFamily:'IBM Plex Mono,monospace',color:'#121212',marginRight:8,fontSize:11}}>{f.numero}</span>
                                  <span style={{textDecoration:'underline',textDecorationStyle:'dotted',textUnderlineOffset:3}}>{f.nombre}</span>
                                </td>
                                <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.cam}</td>
                                <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.sht}</td>
                                {!hideMoney && <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#121212'}}>{f.extras>0?`$ ${f.extras.toLocaleString('es-UY')}`:'-'}</td>}
                                {!hideMoney && <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,background:'#FFF8D6'}}>$ {f.desc.toLocaleString('es-UY')}</td>}
                              </tr>
                            ))
                          }
                          <tr style={{background:'#121212'}}>
                            <td style={{padding:'7px 12px',fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#f2cb12'}}>TOTAL</td>
                            <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totCamAdmin}</td>
                            <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totShtAdmin}</td>
                            {!hideMoney && <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>{totExtrasAdmin>0?`$ ${totExtrasAdmin.toLocaleString('es-UY')}`:'-'}</td>}
                            {!hideMoney && <td style={{padding:'7px 14px',textAlign:'center',fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#f2cb12'}}>$ {totDescAdmin.toLocaleString('es-UY')}</td>}
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  </>
                }
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={()=>setRepResumen(null)}>Cerrar</button>
                <button className="btn btn-ghost" style={{border:'1px solid #2d6a4f',color:'#2d6a4f'}} disabled={mesesOrdenados.length===0} onClick={exportResumenExcel}>↓ Excel</button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Devolución de entrega — artículo usado */}
      {devModal && (() => {
        const { delivery: del, step, selectedLines, lineQtys, estante, altura, ubicacion } = devModal
        const canConfirm = ubicacion && selectedLines.length > 0 && selectedLines.every(i => {
          const q = parseInt(lineQtys[i]||0, 10)
          return q > 0 && q <= (del.lines[i]?.qty||0)
        })
        if (step === 'select') {
          return (
            <div className="modal-backdrop" onClick={() => setDevModal(null)}>
              <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
                <div className="modal-header">
                  <div className="modal-title">Seleccionar artículos a devolver</div>
                  <button className="modal-close" onClick={() => setDevModal(null)}>×</button>
                </div>
                <div className="modal-body">
                  <div style={{fontSize:13,color:'#8a8a82',marginBottom:12}}>Marcá los artículos que se devuelven de la entrega a <strong>{del.persona}</strong></div>
                  {del.lines.map((l, i) => {
                    const checked = selectedLines.includes(i)
                    const qty = lineQtys[i] ?? l.qty
                    return (
                      <div key={i} style={{borderBottom:'1px solid #F0F0EC',padding:'10px 0'}}>
                        <label style={{display:'flex',alignItems:'center',gap:10,cursor:'pointer'}}>
                          <input type="checkbox" checked={checked}
                            onChange={e => setDevModal(p => ({
                              ...p,
                              selectedLines: e.target.checked ? [...p.selectedLines, i] : p.selectedLines.filter(x => x !== i),
                              lineQtys: e.target.checked ? {...p.lineQtys, [i]: l.qty} : p.lineQtys
                            }))}
                            style={{width:16,height:16,cursor:'pointer',flexShrink:0}} />
                          <span style={{flex:1}}>
                            <span style={{fontWeight:600,fontSize:13}}>{l.name||l.code}</span>
                            <span style={{marginLeft:8,fontSize:12,color:'#8a8a82'}}>Talle {l.talle}</span>
                          </span>
                          <span style={{fontFamily:'IBM Plex Mono,monospace',fontSize:11,color:'#8a8a82'}}>{l.code}US</span>
                        </label>
                        {checked && (
                          <div style={{display:'flex',alignItems:'center',gap:8,marginTop:8,paddingLeft:26}}>
                            <label style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Cant. a devolver</label>
                            <input type="number" min="1" max={l.qty}
                              value={qty}
                              onChange={e => setDevModal(p => ({...p, lineQtys: {...p.lineQtys, [i]: parseInt(e.target.value,10)||1}}))}
                              style={{width:64,padding:'4px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,fontFamily:'IBM Plex Mono,monospace',textAlign:'center'}} />
                            <span style={{fontSize:12,color:'#8a8a82'}}>de {l.qty}</span>
                          </div>
                        )}
                      </div>
                    )
                  })}
                </div>
                <div className="modal-footer">
                  <button className="btn btn-ghost" onClick={() => setDevModal(null)}>Cancelar</button>
                  <button className="btn btn-dark" disabled={selectedLines.length === 0}
                    onClick={() => setDevModal(p => ({...p, step:'ubicacion'}))}>
                    Siguiente →
                  </button>
                </div>
              </div>
            </div>
          )
        }
        return (
          <div className="modal-backdrop" onClick={() => setDevModal(null)}>
            <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <div className="modal-title">¿Dónde guardás lo devuelto?</div>
                <button className="modal-close" onClick={() => setDevModal(null)}>×</button>
              </div>
              <div className="modal-body">
                {selectedLines.map(i => del.lines[i]).filter(Boolean).map((l, idx) => {
                  const li = selectedLines[idx]
                  const qty = lineQtys[li] ?? l.qty
                  return (
                    <div key={idx} style={{display:'flex',alignItems:'center',gap:10,padding:'8px 0',borderBottom:'1px solid #F0F0EC'}}>
                      <div style={{flex:1}}>
                        <div style={{fontWeight:600,fontSize:13}}>{l.name||l.code}</div>
                        <div style={{fontSize:12,color:'#8a8a82',marginTop:2}}>Talle {l.talle} · nuevo código: <span style={{fontFamily:'IBM Plex Mono,monospace'}}>{l.code}US</span></div>
                      </div>
                      <div style={{display:'flex',alignItems:'center',gap:6}}>
                        <label style={{fontSize:12,color:'#8a8a82'}}>Cant.</label>
                        <input type="number" min="1" max={l.qty}
                          value={qty}
                          onChange={e => setDevModal(p => ({...p, lineQtys: {...p.lineQtys, [li]: parseInt(e.target.value,10)||1}}))}
                          style={{width:64,padding:'4px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,fontFamily:'IBM Plex Mono,monospace',textAlign:'center'}} />
                        <span style={{fontSize:12,color:'#8a8a82'}}>/ {l.qty}</span>
                      </div>
                    </div>
                  )
                })}
                <div className="form-group" style={{marginTop:14}}>
                  <label className="field-label">Ubicación destino</label>
                  <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
                    <div style={{display:'flex',alignItems:'center',gap:6,flex:1}}>
                      <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Estantería</span>
                      <select className="field-input" style={{flex:1}} value={estante}
                        onChange={e => {
                          const s = e.target.value
                          const sinAlt = SIN_ALTURA.includes(s)
                          const newUbic = sinAlt ? s : s + (sinAlt ? '' : altura)
                          setDevModal(p => ({...p, estante:s, ubicacion: newUbic}))
                        }}>
                        {ESTANTES.map(o => <option key={o} value={o}>{o}</option>)}
                      </select>
                    </div>
                    {!SIN_ALTURA.includes(estante) && (
                      <div style={{display:'flex',alignItems:'center',gap:6,flex:1}}>
                        <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Altura</span>
                        <select className="field-input" style={{flex:1}} value={altura}
                          onChange={e => {
                            const a = e.target.value
                            setDevModal(p => ({...p, altura:a, ubicacion: p.estante + a}))
                          }}>
                          {ALTURAS.map(o => <option key={o} value={o}>{o}</option>)}
                        </select>
                      </div>
                    )}
                  </div>
                  <div style={{marginTop:6,fontSize:12,color:'#8a8a82'}}>Ubicación: <span style={{fontFamily:'IBM Plex Mono,monospace',fontWeight:700,color:'#1a1a1a'}}>{ubicacion}</span></div>
                </div>
              </div>
              <div className="modal-footer">
                {del.lines.length > 1 && <button className="btn btn-ghost" onClick={() => setDevModal(p => ({...p, step:'select'}))}>← Atrás</button>}
                <button className="btn btn-ghost" onClick={() => setDevModal(null)}>Cancelar</button>
                <button className="btn btn-dark" disabled={!canConfirm} onClick={confirmarDevolucionUsado}>
                  ✓ Confirmar devolución
                </button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Plantel — agregar/editar jugador */}
      {plantelModal && (
        <div className="modal-backdrop" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>
          <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">
                {plantelModalSection === 'juego' ? 'Editar — Indumentaria de juego'
                 : plantelModalSection === 'entrenamiento' ? 'Editar — Indumentaria entrenamiento'
                 : plantelModalSection === 'casual' ? 'Editar — Indumentaria casual'
                 : plantelForm.id !== null ? 'Editar jugador' : 'Agregar jugador'}
              </div>
              <button className="modal-close" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>×</button>
            </div>
            <div className="modal-body">
              <div style={{display:'flex',gap:12}}>
                <div className="form-group" style={{width:80}}>
                  <label className="field-label">Número</label>
                  <input className="field-input mono" type="number" min="1" max="99" value={plantelForm.numero}
                    onChange={e => setPlantelForm(p=>({...p,numero:e.target.value}))}
                    placeholder="10" style={{textAlign:'center'}} readOnly={!!plantelModalSection} />
                </div>
                <div className="form-group" style={{flex:1}}>
                  <label className="field-label">Nombre completo</label>
                  <input className="field-input" value={plantelForm.nombre}
                    onChange={e => setPlantelForm(p=>({...p,nombre:e.target.value}))}
                    placeholder="Ej. Maximiliano Olivera" autoFocus readOnly={!!plantelModalSection} />
                </div>
              </div>
              {!plantelModalSection && (
                <div style={{display:'flex',gap:8,marginTop:4}}>
                  {['Jugador','Golero'].map(pos => (
                    <button key={pos} type="button"
                      onClick={() => setPlantelForm(p=>({...p,posicion:pos}))}
                      style={{flex:1,padding:'8px 0',borderRadius:6,border:'2px solid',fontWeight:700,fontSize:13,cursor:'pointer',
                        borderColor: plantelForm.posicion===pos ? '#f2cb12' : '#ECECE8',
                        background: plantelForm.posicion===pos ? '#FFF8D6' : '#fff',
                        color: plantelForm.posicion===pos ? '#7a5800' : '#8a8a82'}}>
                      {pos}
                    </button>
                  ))}
                </div>
              )}
              {(!plantelModalSection || plantelModalSection === 'juego') && (
                <div style={{display:'flex',gap:12,marginTop:4}}>
                  <div className="form-group" style={{flex:1}}>
                    <label className="field-label">Talle Camiseta</label>
                    <select className="field-input" value={plantelForm.talleCamiseta} onChange={e => setPlantelForm(p=>({...p,talleCamiseta:e.target.value}))}>
                      {TALLES_ADULTO.map(t => <option key={t} value={t}>{t}</option>)}
                    </select>
                  </div>
                  <div className="form-group" style={{flex:1}}>
                    <label className="field-label">Talle Short</label>
                    <select className="field-input" value={plantelForm.talleShort} onChange={e => setPlantelForm(p=>({...p,talleShort:e.target.value}))}>
                      {TALLES_ADULTO.map(t => <option key={t} value={t}>{t}</option>)}
                    </select>
                  </div>
                </div>
              )}
              {(!plantelModalSection || plantelModalSection === 'entrenamiento') && (
                <div style={{borderTop:'1px solid #ECECE8',marginTop:12,paddingTop:10}}>
                  <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>ENTRENAMIENTO</div>
                  <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'8px 12px'}}>
                    {[['remera','Remera'],['buzo','Buzo'],['camperaLluvia','Camp. lluvia'],['short','Short'],['pantalon','Pantalón'],['remeraTermica','Rem. térmica'],['calza','Calza']].map(([k,label])=>(
                      <div key={k}>
                        <label style={{fontSize:11,color:'#8a8a82',display:'block',marginBottom:2}}>{label}</label>
                        <select style={{width:'100%',padding:'5px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                          value={(plantelForm.tallesEntrenamiento||{})[k]||''}
                          onChange={e=>setPlantelForm(p=>({...p,tallesEntrenamiento:{...(p.tallesEntrenamiento||{}),[k]:e.target.value}}))}>
                          <option value="">—</option>
                          {TALLES_ADULTO.map(t=><option key={t} value={t}>{t}</option>)}
                        </select>
                      </div>
                    ))}
                  </div>
                </div>
              )}
              {(!plantelModalSection || plantelModalSection === 'casual') && (
                <div style={{borderTop:'1px solid #ECECE8',marginTop:12,paddingTop:10}}>
                  <div style={{fontSize:11,fontWeight:700,letterSpacing:'.04em',color:'#8a8a82',marginBottom:8}}>CASUAL</div>
                  <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'8px 12px'}}>
                    {[['remera','Remera'],['campera','Campera'],['pantalon','Pantalón'],['short','Short']].map(([k,label])=>(
                      <div key={k}>
                        <label style={{fontSize:11,color:'#8a8a82',display:'block',marginBottom:2}}>{label}</label>
                        <select style={{width:'100%',padding:'5px 8px',border:'1px solid #D9D9D4',borderRadius:6,fontSize:13,background:'#fff'}}
                          value={(plantelForm.tallesCasual||{})[k]||''}
                          onChange={e=>setPlantelForm(p=>({...p,tallesCasual:{...(p.tallesCasual||{}),[k]:e.target.value}}))}>
                          <option value="">—</option>
                          {TALLES_ADULTO.map(t=><option key={t} value={t}>{t}</option>)}
                        </select>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={() => { setPlantelModal(false); setPlantelModalSection(null) }}>Cancelar</button>
              <button className="btn btn-dark" onClick={savePlantelJugador}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Detalle de receptor */}
      {selectedReceptor && (() => {
        const rData = receptorCards.find(r => r.name === selectedReceptor)
        const rDeliveries = deliveryRows.filter(d => d.receptor === selectedReceptor).sort((a,b) => b.fecha.localeCompare(a.fecha))
        return (
          <div className="modal-backdrop" onClick={() => setSelectedReceptor(null)}>
            <div className="modal modal-md" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <div style={{display:'flex',gap:12,alignItems:'center'}}>
                  <div className="avatar xl">{rData?.ini}</div>
                  <div>
                    <div className="modal-title">{selectedReceptor}</div>
                    <div style={{fontSize:12.5,color:'#8a8a82',marginTop:2}}>{rData?.count} entregas · {rData?.unidades} unidades totales</div>
                  </div>
                </div>
                <button className="modal-close" onClick={() => setSelectedReceptor(null)}>×</button>
              </div>
              <div className="modal-body" style={{padding:0,maxHeight:'65vh',overflowY:'auto'}}>
                {rDeliveries.length === 0
                  ? <div style={{padding:24,textAlign:'center',color:'#8a8a82'}}>Sin entregas registradas.</div>
                  : rDeliveries.map(d => {
                      const st = d.status || 'aceptado'
                      const stStyle = st==='pendiente'
                        ? {background:'#FFF8D6',color:'#7a5800',border:'1px solid #f2cb12'}
                        : st==='rechazado'
                        ? {background:'#FBEAE8',color:'#C2473D',border:'1px solid #C2473D'}
                        : st==='pendiente_separar'
                        ? {background:'#FFF3E0',color:'#B45309',border:'1px solid #F59E0B'}
                        : {background:'#EDF7F2',color:'#2e9b5e',border:'1px solid #2e9b5e'}
                      const stLabel = st==='pendiente'?'Pendiente':st==='rechazado'?'Rechazado':st==='pendiente_separar'?'Pend. separar':'Aceptado'
                      return (
                        <div key={d.id} className="clickable"
                          style={{display:'flex',alignItems:'center',gap:10,padding:'12px 20px',borderBottom:'1px solid #F0F0EC'}}
                          onClick={() => { setSelectedReceptor(null); setSelectedDeliveryId(d.id) }}>
                          <div style={{flex:1}}>
                            <div style={{fontWeight:600,fontSize:13.5}}>{d.persona}</div>
                            <div style={{fontSize:11.5,color:'#8a8a82',marginTop:2}}>{d.fecha} · {d.totalUd} u.</div>
                          </div>
                          <span style={{...stStyle,borderRadius:5,padding:'3px 9px',fontSize:11,fontWeight:700,whiteSpace:'nowrap'}}>{stLabel}</span>
                          <span style={{color:'#C8C8C0',fontSize:20,marginLeft:4}}>›</span>
                        </div>
                      )
                    })
                }
              </div>
              <div className="modal-footer">
                <button className="btn btn-ghost" onClick={() => setSelectedReceptor(null)}>Cerrar</button>
              </div>
            </div>
          </div>
        )
      })()}

      {/* Modal: Entrega / Devolución */}
      {modal === 'entrega' && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-lg" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">{ndIsDev ? 'Registrar devolución' : 'Registrar entrega'}</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <div className="form-group">
                <label className="field-label">{ndIsDev ? 'Integrante que devuelve' : 'Integrante que recibe'}</label>
                <input className="field-input" value={nd.persona} onChange={e => setNd(p=>({...p,persona:e.target.value}))} placeholder="Ej. Maximiliano Olivera" />
              </div>
              <div className="form-group">
                <label className="field-label">Observaciones <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <textarea className="field-input" value={nd.obs||''} onChange={e => setNd(p=>({...p,obs:e.target.value}))}
                  placeholder="Ej. Entrega para partido del sábado" rows={2}
                  style={{resize:'vertical',minHeight:60,fontFamily:'inherit',fontSize:14}} />
              </div>
              <div className="form-group">
                <label className="field-label">Fecha <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional — por defecto hoy)</span></label>
                <input type="date" className="field-input" value={nd.fecha
                  ? nd.fecha.split('/').reverse().join('-')
                  : new Date().toISOString().slice(0,10)}
                  onChange={e => {
                    const [y,m,d] = e.target.value.split('-')
                    setNd(p=>({...p, fecha: d+'/'+m+'/'+y}))
                  }} />
              </div>
              <div className="form-group">
                <label className="field-label">Grupo / Plantel</label>
                <select className="field-input" value={nd.receptor} onChange={e => setNd(p=>({...p,receptor:e.target.value,paga:null,estampados:[],disciplina:''}))}>
                  <option value="">Seleccionar grupo…</option>
                  {RECEPTORES.map(o => <option key={o} value={o}>{o}</option>)}
                </select>
              </div>
              {nd.receptor === 'Deportes Anexos' && (
                <div className="form-group">
                  <label className="field-label">Disciplina</label>
                  <select className="field-input" value={nd.disciplina} onChange={e => setNd(p=>({...p,disciplina:e.target.value}))}>
                    <option value="">— Seleccioná una disciplina —</option>
                    {DISCIPLINAS_DEPORTES_ANEXOS.map(d => <option key={d} value={d}>{d}</option>)}
                  </select>
                </div>
              )}
              {!ndIsDev && (
                <div className="form-group">
                  <label className="field-label">Enviar a usuario registrado <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                  <select className="field-input" value={nd.toUser} onChange={e => {
                    const u = receptorUsers.find(x => x.username === e.target.value)
                    const norm = s => (s||'').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'')
                    const matchedReceptor = u ? (RECEPTORES.find(r => norm(r) === norm(u.categoria)) || '') : ''
                    setNd(p=>({...p, toUser:e.target.value, persona: u ? u.displayName : p.persona, receptor: matchedReceptor || p.receptor}))
                  }}>
                    <option value="">Sin usuario específico</option>
                    {receptorUsers.map(u => <option key={u.username} value={u.username}>{u.displayName} ({u.username})</option>)}
                  </select>
                  {receptorUsers.length === 0 && <div style={{marginTop:6,fontSize:12,color:'#8a8a82'}}>No hay usuarios receptores registrados aún.</div>}
                  {nd.toUser && <div style={{marginTop:6,fontSize:12,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:6,padding:'6px 10px'}}>La entrega quedará pendiente de confirmación por el receptor.</div>}
                </div>
              )}
              {!hideMoney && nd.receptor === 'Protocolo' && !ndIsDev && (
                <div className="form-group">
                  <label className="field-label">¿Paga?</label>
                  <div style={{display:'flex',gap:8}}>
                    {[['si','SÍ'],['no','NO'],['descuento','DESC. SALARIO']].map(([v,label]) => (
                      <button key={v} style={{flex:1,padding:'7px 0',borderRadius:6,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:12,
                        background:nd.paga===v?'#f2cb12':'#F5F5F0',
                        borderColor:nd.paga===v?'#e6be00':'#E0E0DA',
                        color:nd.paga===v?'#121212':'#8a8a82'}}
                        onClick={() => setNd(p=>({...p,paga:v,estampados:v==='si'?p.estampados:[]}))}>
                        {label}
                      </button>
                    ))}
                  </div>
                  {nd.paga === 'si' && nd.lines.length > 0 && (
                    <div style={{marginTop:10,padding:'8px 12px',background:'#F0FAF4',border:'1px solid #b6e4c8',borderRadius:6,fontSize:13,color:'#1a5c33'}}>
                      {ndEstampado > 0 ? (
                        <>
                          <div style={{display:'flex',justifyContent:'space-between',marginBottom:3}}>
                            <span>Indumentaria (50%)</span>
                            <span>$ {(ndMonto-ndEstampado).toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                          </div>
                          <div style={{display:'flex',justifyContent:'space-between',marginBottom:5}}>
                            <span>Estampado</span>
                            <span>$ {ndEstampado.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                          </div>
                          <div style={{borderTop:'1px solid #b6e4c8',paddingTop:5,display:'flex',justifyContent:'space-between',fontWeight:700}}>
                            <span>Total a cobrar</span>
                            <b style={{fontSize:15}}>$ {ndMonto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</b>
                          </div>
                        </>
                      ) : (
                        <span>Total a cobrar: <b style={{fontSize:15}}>$ {ndMonto.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</b></span>
                      )}
                    </div>
                  )}
                </div>
              )}
              {!hideMoney && nd.receptor === 'Protocolo' && !ndIsDev && nd.paga === 'si' && (
                <div className="form-group">
                  <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:8}}>
                    <label className="field-label" style={{marginBottom:0}}>Estampados</label>
                    <button style={{padding:'4px 12px',borderRadius:5,border:'1px solid #E0E0DA',background:'#F5F5F0',cursor:'pointer',fontWeight:700,fontSize:12.5,color:'#4a4a42'}}
                      onClick={() => setNd(p=>({...p,estampados:[...p.estampados,{id:Date.now(),numero:'',nombre:false}]}))}>
                      + Agregar prenda
                    </button>
                  </div>
                  {nd.estampados.length === 0 && (
                    <div style={{fontSize:12.5,color:'#8a8a82',fontStyle:'italic'}}>Sin estampados — hacé clic en "+ Agregar prenda" para cada prenda que lleve estampado.</div>
                  )}
                  {nd.estampados.map((e,i) => {
                    const digits = String(e.numero||'').replace(/\D/g,'').length
                    const cost = digits*180+(e.nombre?200:0)
                    return (
                      <div key={e.id} style={{display:'flex',gap:6,alignItems:'center',marginBottom:6,padding:'8px 10px',background:'#F5F5F0',borderRadius:6,border:'1px solid #E0E0DA'}}>
                        <span style={{fontSize:11,color:'#8a8a82',fontWeight:700,minWidth:18}}>#{i+1}</span>
                        <input type="text" placeholder="Número (ej: 10)" className="field-input"
                          value={e.numero} style={{flex:1,minWidth:0}}
                          onChange={ev => setNd(p=>({...p,estampados:p.estampados.map(x=>x.id===e.id?{...x,numero:ev.target.value}:x)}))} />
                        <button style={{padding:'5px 10px',borderRadius:5,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:12,whiteSpace:'nowrap',
                          background:e.nombre?'#121212':'#F5F5F0',borderColor:e.nombre?'#121212':'#E0E0DA',color:e.nombre?'#f2cb12':'#8a8a82'}}
                          onClick={() => setNd(p=>({...p,estampados:p.estampados.map(x=>x.id===e.id?{...x,nombre:!x.nombre}:x)}))}>
                          Nombre
                        </button>
                        <span style={{fontSize:12,color:'#1a5c33',fontWeight:700,minWidth:52,textAlign:'right'}}>{cost>0?`$${cost.toLocaleString('es-UY')}`:'—'}</span>
                        <button style={{background:'none',border:'none',cursor:'pointer',color:'#C2473D',fontSize:18,lineHeight:1,padding:'0 2px',fontWeight:700}}
                          onClick={() => setNd(p=>({...p,estampados:p.estampados.filter(x=>x.id!==e.id)}))}>×</button>
                      </div>
                    )
                  })}
                  {nd.estampados.length > 0 && ndEstampado > 0 && (
                    <div style={{marginTop:2,padding:'6px 10px',background:'#F0FAF4',border:'1px solid #b6e4c8',borderRadius:6,fontSize:12.5,color:'#1a5c33',fontWeight:600,display:'flex',justifyContent:'space-between'}}>
                      <span>Total estampado</span>
                      <span>$ {ndEstampado.toLocaleString('es-UY',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>
                    </div>
                  )}
                </div>
              )}
              <div style={{background:'#FAFAF8',border:'1px solid #ECECE8',borderRadius:8,padding:16}}>
                <div style={{fontSize:12.5,fontWeight:700,color:'#4a4a42',marginBottom:11}}>Agregar artículo</div>
                <div style={{display:'flex',flexDirection:'column',gap:10}}>
                  <div style={{position:'relative'}}>
                    <input
                      className="field-input"
                      placeholder="Buscar prenda por nombre…"
                      autoComplete="off"
                      value={nd.cCode ? (ndA ? ndA.name : nd.cCode) : nd.cSearch}
                      onChange={e => setNd(p=>({...p, cSearch:e.target.value, cCode:'', cTalle:'', cQty:''}))}
                      onBlur={() => setTimeout(() => setNd(p => p.cCode ? p : {...p, cSearch:''}), 150)}
                    />
                    {!nd.cCode && nd.cSearch && (
                      <div onMouseDown={e => e.preventDefault()} style={{position:'absolute',top:'calc(100% + 4px)',left:0,right:0,background:'#fff',border:'1px solid #ECECE8',borderRadius:8,zIndex:200,maxHeight:220,overflowY:'auto',boxShadow:'0 4px 16px rgba(0,0,0,.12)'}}>
                        {(() => {
                          const term = normStr(nd.cSearch)
                          const seen = new Set()
                          const unique = articles.filter(a => {
                            if(seen.has(a.code)) return false
                            seen.add(a.code)
                            return normStr(a.name||'').includes(term) || normStr(a.code||'').includes(term)
                          })
                          return unique.length === 0
                            ? <div style={{padding:'10px 14px',fontSize:13,color:'#8a8a82'}}>Sin resultados</div>
                            : unique.map(a => (
                              <div key={a.code} style={{padding:'9px 14px',cursor:'pointer',borderBottom:'1px solid #F2F2EE',fontSize:13}} onClick={() => setNd(p=>({...p, cCode:a.code, cSearch:'', cUbic:'', cTalle:'', cQty:''}))}>
                                <span style={{fontWeight:600}}>{a.name}</span>
                                <span style={{color:'#8a8a82',fontSize:11.5,marginLeft:8}}>{a.code}</span>
                              </div>
                            ))
                        })()}
                      </div>
                    )}
                  </div>
                  {nd.cCode && ndHasMultiUbic && (
                    <div>
                      <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginBottom:6}}>UBICACIÓN</div>
                      <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
                        {ndUbics.map(ubic => (
                          <button key={ubic} onClick={() => setNd(p=>({...p, cUbic:ubic, cTalle:'', cQty:''}))}
                            style={{padding:'5px 14px',borderRadius:5,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:12.5,
                              background: nd.cUbic===ubic ? '#121212' : '#F5F5F0',
                              color: nd.cUbic===ubic ? '#f2cb12' : '#5a5a52',
                              borderColor: nd.cUbic===ubic ? '#121212' : '#E0E0DA'}}>
                            {ubic}
                          </button>
                        ))}
                      </div>
                    </div>
                  )}
                  <div className="nd-tallerow">
                    <select className="field-input" value={nd.cTalle} onChange={e => setNd(p=>({...p,cTalle:e.target.value}))}
                      disabled={ndHasMultiUbic && !nd.cUbic}>
                      <option value="">{ndHasMultiUbic && !nd.cUbic ? 'Elegí ubicación primero' : 'Talle…'}</option>
                      {ndTalleOptions.map(t => <option key={t.value} value={t.value}>{t.label}</option>)}
                    </select>
                    <input type="number" min="1" className="field-input" value={nd.cQty} onChange={e => setNd(p=>({...p,cQty:e.target.value}))} placeholder="Cantidad" />
                    <button className="btn btn-dark" onClick={ndAddLine}>Agregar</button>
                  </div>
                  {stockHint && <div style={{fontSize:11.5,color:'#8a8a82'}}>{stockHint}</div>}
                </div>
              </div>
              {nd.lines.length > 0 && (
                <div style={{border:'1px solid #ECECE8',borderRadius:8,overflow:'hidden'}}>
                  {nd.lines.map((l,i) => (
                    <div key={i} style={{display:'flex',alignItems:'center',gap:12,padding:'11px 14px',borderBottom:'1px solid #F2F2EE'}}>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontWeight:600,fontSize:13}}>{codeName[l.code]||l.code}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82'}}>Talle {l.talle}</div>
                      </div>
                      <div className="mono" style={{fontWeight:600,fontSize:13}}>×{l.qty}</div>
                      <button style={{background:'none',border:'none',color:'#C2473D',fontSize:18,cursor:'pointer',padding:0,lineHeight:1}} onClick={() => setNd(p=>({...p,lines:p.lines.filter((_,j)=>j!==i)}))}>×</button>
                    </div>
                  ))}
                </div>
              )}
            </div>
            <div className="modal-footer">
              <span style={{fontSize:13,color:'#8a8a82'}}>Total: <b style={{color:'#1a1a1a'}}>{ndTotal}</b> unidades</span>
              <div style={{flex:1}}/>
              {!ndIsDev && nd.lines.length > 0 && (
                <button className="btn btn-ghost" onClick={printPedido} title="Imprimir pedido en PDF">🖨 Imprimir Pedido</button>
              )}
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn" style={{background:ndOk?'#f2cb12':'#EDE9D2',color:ndOk?'#121212':'#a89e6a',cursor:ndOk?'pointer':'not-allowed'}} onClick={ndConfirm}>
                {ndIsDev ? 'Confirmar devolución' : 'Confirmar entrega'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Nuevo artículo */}
      {modal === 'articulo' && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-lg" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Nuevo artículo</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <div className="form-cols-2" style={{gap:12}}>
                <div className="form-group">
                  <label className="field-label">Código (SKU)</label>
                  <input className="field-input mono" value={na.code} onChange={e => {
                    const code = e.target.value.toUpperCase()
                    const existing = db.articles.find(a => a.code === code)
                    setNa(p => ({
                      ...p,
                      code,
                      ...(existing ? { name: existing.name, cat: existing.cat || p.cat, precio: existing.precio != null ? String(existing.precio) : p.precio } : {})
                    }))
                  }} placeholder="CAM-XXX-26" />
                  {(() => {
                    const existing = na.code ? db.articles.find(a => a.code === na.code && (a.sizes||[]).reduce((s,z)=>s+z.qty,0) > 0) : null
                    if (!existing?.ubic) return null
                    return (
                      <div style={{marginTop:6,fontSize:12,color:'#7a5800',background:'#FFF8D6',border:'1px solid #f2cb12',borderRadius:6,padding:'6px 10px',display:'flex',justifyContent:'space-between',alignItems:'center',gap:8}}>
                        <span>Ya existe en <b>{existing.ubic}</b></span>
                        <button type="button" onClick={() => {
                          const ubic = existing.ubic
                          const isT = SIN_ALTURA.includes(ubic)
                          setNa(p => ({...p, estante: isT ? ubic : ubic.slice(0,-1), altura: isT ? 'A' : ubic.slice(-1)}))
                        }} style={{padding:'3px 10px',borderRadius:5,border:'1px solid #e6be00',background:'#f2cb12',color:'#121212',fontWeight:700,fontSize:11.5,cursor:'pointer',whiteSpace:'nowrap'}}>
                          Usar ubicación
                        </button>
                      </div>
                    )
                  })()}
                </div>
                <div className="form-group">
                  <label className="field-label">Categoría</label>
                  <select className="field-input" value={na.cat} onChange={e => setNa(p=>({...p,cat:e.target.value}))}>
                    {CATEGORIAS.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Nombre del artículo</label>
                <input className="field-input" value={na.name} onChange={e => setNa(p=>({...p,name:e.target.value}))} placeholder="Ej. Camiseta Titular 2026" />
              </div>
              <div className="form-group">
                <label className="field-label">Detalle <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <input className="field-input" value={na.detalle||''} onChange={e => setNa(p=>({...p,detalle:e.target.value}))} placeholder="Ej. Manga corta, color azul marino" maxLength={80} />
              </div>
              <div className="form-group">
                <label className="field-label">Precio Tienda (Socio) <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <input type="number" min="0" step="0.01" className="field-input" value={na.precio} onChange={e => setNa(p=>({...p,precio:e.target.value}))} placeholder="0.00" />
              </div>
              <div className="form-group">
                <label className="field-label">Talles</label>
                <div style={{display:'flex',gap:8,marginBottom:10}}>
                  {['adulto','nino'].map(t => (
                    <button key={t} style={{flex:1,padding:'7px 0',borderRadius:6,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:13,
                      background:na.tipo===t?'#f2cb12':'#F5F5F0',
                      borderColor:na.tipo===t?'#b89900':'#E0E0DA',
                      color:na.tipo===t?'#121212':'#8a8a82'}}
                      onClick={() => setNa(p=>({...p,tipo:t,tallesArr:[],tallesMins:{},tallesQty:{}}))}>
                      {t==='adulto'?'ADULTO':'NIÑO'}
                    </button>
                  ))}
                </div>
                <div className="talle-grid">
                  {(na.tipo==='nino' ? TALLES_NINO : TALLES_ADULTO).map(t => (
                    <button key={t} className={`talle-btn${na.tallesArr.includes(t)?' active':''}`} onClick={() => naToggleTalle(t)}>{t}</button>
                  ))}
                </div>
                {na.tallesArr.length > 0 && (
                  <div style={{marginTop:14,border:'1px solid #E7E7E3',borderRadius:8,overflow:'hidden'}}>
                    <div style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr',background:'#FAFAF8',padding:'8px 12px',borderBottom:'1px solid #E7E7E3'}}>
                      <div style={{fontSize:11,fontWeight:700,color:'#8a8a82'}}>TALLE</div>
                      <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>STOCK INICIAL</div>
                      <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>MÍN.</div>
                    </div>
                    {na.tallesArr.map(t => (
                      <div key={t} style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr',gap:8,padding:'8px 12px',borderBottom:'1px solid #F0F0EC',alignItems:'center'}}>
                        <span style={{fontWeight:700,fontSize:13.5}}>{t}</span>
                        <input type="number" min="0" className="field-input" style={{height:36,textAlign:'center',padding:'0 8px'}}
                          value={na.tallesQty[t]||''} onChange={e => setNa(p=>({...p,tallesQty:{...p.tallesQty,[t]:parseInt(e.target.value,10)||0}}))} placeholder="0" />
                        <input type="number" min="0" className="field-input" style={{height:36,textAlign:'center',padding:'0 8px'}}
                          value={na.tallesMins[t]||''} onChange={e => setNa(p=>({...p,tallesMins:{...p.tallesMins,[t]:parseInt(e.target.value,10)||0}}))} placeholder="0" />
                      </div>
                    ))}
                    <div style={{padding:'8px 14px',background:'#FAFAF8',textAlign:'right',fontSize:12.5,color:'#8a8a82'}}>
                      Total: <b style={{color:'#1a1a1a',fontFamily:'IBM Plex Mono,monospace'}}>{Object.values(na.tallesQty).reduce((a,b)=>a+b,0)}</b> u.
                    </div>
                  </div>
                )}
              </div>
              <div className="form-group">
                <label className="field-label">Ubicación en depósito</label>
                <div className="form-cols-2" style={{gap:12}}>
                  <div style={{display:'flex',alignItems:'center',gap:8}}>
                    <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Estantería</span>
                    <select className="field-input" style={{flex:1}} value={na.estante} onChange={e => setNa(p=>({...p,estante:e.target.value}))}>
                      {ESTANTES.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                  {!SIN_ALTURA.includes(na.estante) && (
                  <div style={{display:'flex',alignItems:'center',gap:8}}>
                    <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Altura</span>
                    <select className="field-input" style={{flex:1}} value={na.altura} onChange={e => setNa(p=>({...p,altura:e.target.value}))}>
                      {ALTURAS.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                  )}
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Fotos <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional · máx. 6)</span></label>
                {(na.photos||[]).length > 0 && (
                  <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(90px,1fr))',gap:8,marginBottom:8}}>
                    {(na.photos||[]).map((src,i) => (
                      <div key={i} style={{position:'relative'}}>
                        <img src={src} alt={`foto ${i+1}`} style={{width:'100%',aspectRatio:'1',objectFit:'cover',borderRadius:8,border:'1px solid #E0E0DA'}} />
                        <button type="button" onClick={()=>setNa(p=>({...p,photos:p.photos.filter((_,j)=>j!==i)}))}
                          style={{position:'absolute',top:4,right:4,width:20,height:20,borderRadius:'50%',border:'none',background:'rgba(0,0,0,0.55)',color:'#fff',fontSize:11,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',lineHeight:1}}>✕</button>
                      </div>
                    ))}
                  </div>
                )}
                {(na.photos||[]).length < 6 && (
                  <label style={{display:'flex',alignItems:'center',gap:10,cursor:'pointer',padding:'10px 14px',border:'2px dashed #E0E0DA',borderRadius:8,color:'#8a8a82',fontSize:13}}>
                    <span style={{fontSize:20}}>📷</span>
                    <span>{(na.photos||[]).length === 0 ? 'Subir foto…' : 'Agregar otra foto…'}</span>
                    <input type="file" accept="image/*" multiple style={{display:'none'}} onChange={async e => {
                      const files = [...(e.target.files||[])].slice(0, 6-(na.photos||[]).length)
                      showToast('Subiendo foto…')
                      const urls = (await Promise.all(files.map(compressImage))).filter(Boolean)
                      setNa(p => ({...p, photos:[...(p.photos||[]),...urls].slice(0,6)}))
                      e.target.value = ''
                    }} />
                  </label>
                )}
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn" style={{background:na.code&&na.name?'#121212':'#E7E7E3',color:na.code&&na.name?'#fff':'#a0a098',cursor:na.code&&na.name?'pointer':'not-allowed'}} onClick={naConfirm}>
                Crear artículo
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Registrar entrada */}
      {modal === 'reponer' && selA && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Registrar entrada</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body">
              <div style={{fontSize:13,color:'#8a8a82',marginBottom:4}}>{selA.name} <span className="mono">· {selA.code}</span></div>
              <div style={{fontSize:12,color:'#9a7d00',background:'#FBF7E3',padding:'6px 10px',borderRadius:6,marginBottom:14}}>Ubicación: <b>{selA.ubic||'—'}</b></div>
              <div style={{border:'1px solid #E7E7E3',borderRadius:8,overflow:'hidden'}}>
                <div style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr',background:'#FAFAF8',padding:'8px 12px',borderBottom:'1px solid #E7E7E3'}}>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82'}}>TALLE</div>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>STOCK ACTUAL</div>
                  <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>AGREGAR</div>
                </div>
                {selA.sizes.map(s => (
                  <div key={s.talle} style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr',gap:8,padding:'8px 12px',borderBottom:'1px solid #F0F0EC',alignItems:'center'}}>
                    <div style={{fontWeight:700,fontSize:13}}>{s.talle}</div>
                    <div style={{textAlign:'center',fontSize:13,color:'#8a8a82'}}>{s.qty}</div>
                    <input type="number" min="0" className="field-input" style={{textAlign:'center',padding:'4px 8px'}}
                      value={rep.qtys[s.talle]||''} onChange={e => setRep(p=>({...p,qtys:{...p.qtys,[s.talle]:e.target.value}}))} placeholder="0" />
                  </div>
                ))}
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn btn-yellow" onClick={repConfirm}>Sumar al stock</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Ajuste de stock */}
      {modal === 'ajuste' && selA && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Ajuste de stock</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body">
              <div style={{fontSize:13,color:'#8a8a82',marginBottom:4}}>{selA.name} <span className="mono">· {selA.code}</span></div>
              <div style={{fontSize:12,color:'#9a7d00',background:'#FBF7E3',padding:'6px 10px',borderRadius:6,marginBottom:10}}>Ubicación: <b>{selA.ubic||'—'}</b></div>
              <div style={{fontSize:12,color:'#9a7d00',background:'#FBF7E3',padding:'8px 12px',borderRadius:6,marginBottom:16}}>
                Corrección por recuento: ingresá la cantidad física real contada. El sistema registra la diferencia.
              </div>
              <div className="form-cols-2" style={{gap:12}}>
                <div className="form-group">
                  <label className="field-label">Talle</label>
                  <select className="field-input" value={aj.talle} onChange={e => setAj(p=>({...p,talle:e.target.value}))}>
                    <option value="">Talle…</option>
                    {ajTalleOptions.map(t => <option key={t.value} value={t.value}>{t.label}</option>)}
                  </select>
                </div>
                <div className="form-group">
                  <label className="field-label">Cantidad real contada</label>
                  <input type="number" min="0" className="field-input" value={aj.cantidad} onChange={e => setAj(p=>({...p,cantidad:e.target.value}))} placeholder="0" />
                </div>
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn btn-dark" onClick={ajConfirm}>Aplicar ajuste</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Editar artículo */}
      {modal === 'edit' && editing && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-md" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Editar artículo</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <div className="form-cols-2" style={{gap:12}}>
                <div className="form-group">
                  <label className="field-label">Código (SKU)</label>
                  <input className="field-input mono" value={editing.code} onChange={e => setEditing(p=>({...p,code:e.target.value}))} />
                </div>
                <div className="form-group">
                  <label className="field-label">Categoría</label>
                  <select className="field-input" value={editing.cat} onChange={e => setEditing(p=>({...p,cat:e.target.value}))}>
                    {CATEGORIAS.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Nombre del artículo</label>
                <input className="field-input" value={editing.name} onChange={e => setEditing(p=>({...p,name:e.target.value}))} />
              </div>
              <div className="form-group">
                <label className="field-label">Detalle <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional)</span></label>
                <input className="field-input" value={editing.detalle||''} onChange={e => setEditing(p=>({...p,detalle:e.target.value}))} placeholder="Ej. Manga corta, color azul marino" maxLength={80} />
              </div>
              <div className="form-cols-2" style={{gap:12}}>
                <div className="form-group">
                  <label className="field-label">Ubicación <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(ej. 3B, 0O)</span></label>
                  <input className="field-input mono" value={editing.ubic} onChange={e => setEditing(p=>({...p,ubic:e.target.value}))} placeholder="1A" />
                </div>
                <div className="form-group">
                  <label className="field-label">Precio Tienda (Socio)</label>
                  <input type="number" min="0" step="0.01" className="field-input" value={editing.precio} onChange={e => setEditing(p=>({...p,precio:e.target.value}))} placeholder="0.00" />
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Talles</label>
                {(() => {
                  const sizes = editing.sizes || []
                  const activeTalles = new Set(sizes.map(s => s.talle))
                  const allTalles = [...TALLES_ADULTO, ...TALLES_NINO]
                  const toggleTalle = (t) => {
                    const existing = sizes.find(s => s.talle === t)
                    if (existing) {
                      if (existing.qty > 0) { showToast('Tiene ' + existing.qty + ' u. en stock. Usá Ajustar stock primero.'); return }
                      setEditing(p => ({...p, sizes: p.sizes.filter(s => s.talle !== t)}))
                    } else {
                      setEditing(p => ({...p, sizes: [...p.sizes, {talle:t, qty:0, min:0}]}))
                    }
                  }
                  return (
                    <>
                      <div className="talle-grid" style={{marginBottom: sizes.length > 0 ? 12 : 0}}>
                        {allTalles.map(t => (
                          <button key={t} type="button"
                            className={`talle-btn${activeTalles.has(t) ? ' active' : ''}`}
                            onClick={() => toggleTalle(t)}>{t}</button>
                        ))}
                      </div>
                      {sizes.length > 0 && (
                        <div style={{border:'1px solid #E7E7E3',borderRadius:8,overflow:'hidden'}}>
                          <div style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr 36px',background:'#FAFAF8',padding:'7px 12px',borderBottom:'1px solid #E7E7E3'}}>
                            <div style={{fontSize:11,fontWeight:700,color:'#8a8a82'}}>TALLE</div>
                            <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>STOCK</div>
                            <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',textAlign:'center'}}>MÍN.</div>
                            <div/>
                          </div>
                          {TALLE_ORDER.filter(t => activeTalles.has(t)).concat(sizes.filter(s=>!TALLE_ORDER.includes(s.talle)).map(s=>s.talle)).map(t => {
                            const sz = sizes.find(s => s.talle === t); if(!sz) return null
                            const isNew = !(editing._origSizes||[]).find(o=>o.talle===t) && sz.qty === 0
                            return (
                              <div key={t} style={{display:'grid',gridTemplateColumns:'56px 1fr 1fr 36px',gap:6,padding:'7px 12px',borderBottom:'1px solid #F0F0EC',alignItems:'center'}}>
                                <span style={{fontWeight:700,fontSize:13.5}}>{t}</span>
                                {isNew
                                  ? <input type="number" min="0" className="field-input" style={{height:32,textAlign:'center',padding:'0 6px',fontSize:13}}
                                      value={sz.qty||''} placeholder="0"
                                      onChange={e => setEditing(p=>({...p,sizes:p.sizes.map(s=>s.talle===t?{...s,qty:parseInt(e.target.value,10)||0}:s)}))} />
                                  : <span style={{textAlign:'center',fontWeight:600,fontFamily:'IBM Plex Mono,monospace',color:'#1a1a1a'}}>{sz.qty}</span>
                                }
                                <input type="number" min="0" className="field-input" style={{height:32,textAlign:'center',padding:'0 6px',fontSize:13}}
                                  value={sz.min||''} placeholder="0"
                                  onChange={e => setEditing(p=>({...p,sizes:p.sizes.map(s=>s.talle===t?{...s,min:parseInt(e.target.value,10)||0}:s)}))} />
                                <button type="button" onClick={() => toggleTalle(t)}
                                  style={{width:24,height:24,borderRadius:'50%',border:'none',background:'#FBEAE8',color:'#C2473D',fontSize:14,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',fontWeight:700}}>×</button>
                              </div>
                            )
                          })}
                        </div>
                      )}
                    </>
                  )
                })()}
              </div>
              <div className="form-group">
                <label className="field-label">Fotos <span style={{fontSize:11,color:'#8a8a82',fontWeight:400}}>(opcional · máx. 6)</span></label>
                {(editing.photos||[]).length > 0 && (
                  <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(90px,1fr))',gap:8,marginBottom:8}}>
                    {(editing.photos||[]).map((src,i) => (
                      <div key={i} style={{position:'relative'}}>
                        <img src={src} alt={`foto ${i+1}`} style={{width:'100%',aspectRatio:'1',objectFit:'cover',borderRadius:8,border:'1px solid #E0E0DA'}} />
                        <button type="button" onClick={()=>setEditing(p=>({...p,photos:p.photos.filter((_,j)=>j!==i)}))}
                          style={{position:'absolute',top:4,right:4,width:20,height:20,borderRadius:'50%',border:'none',background:'rgba(0,0,0,0.55)',color:'#fff',fontSize:11,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',lineHeight:1}}>✕</button>
                      </div>
                    ))}
                  </div>
                )}
                {(editing.photos||[]).length < 6 && (
                  <label style={{display:'flex',alignItems:'center',gap:10,cursor:'pointer',padding:'10px 14px',border:'2px dashed #E0E0DA',borderRadius:8,color:'#8a8a82',fontSize:13}}>
                    <span style={{fontSize:20}}>📷</span>
                    <span>{(editing.photos||[]).length === 0 ? 'Subir foto…' : 'Agregar otra foto…'}</span>
                    <input type="file" accept="image/*" multiple style={{display:'none'}} onChange={async e => {
                      const files = [...(e.target.files||[])].slice(0, 6-(editing.photos||[]).length)
                      showToast('Subiendo foto…')
                      const urls = (await Promise.all(files.map(compressImage))).filter(Boolean)
                      setEditing(p => ({...p, photos:[...(p.photos||[]),...urls].slice(0,6)}))
                      e.target.value = ''
                    }} />
                  </label>
                )}
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn btn-yellow" onClick={saveEdit}>Guardar cambios</button>
            </div>
          </div>
        </div>
      )}

      {/* Confirm dialog */}
      {confirm && (
        <div className="modal-backdrop" style={{zIndex:55}} onClick={() => setConfirm(null)}>
          <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
            <div className="modal-body">
              <div style={{display:'flex',alignItems:'center',gap:12,marginBottom:12}}>
                <span style={{width:38,height:38,borderRadius:'50%',background:'#FBEAE8',color:'#C2473D',display:'flex',alignItems:'center',justifyContent:'center',fontSize:18,flexShrink:0}}>✕</span>
                <div style={{fontWeight:800,fontSize:17}}>{confirm.title}</div>
              </div>
              <div style={{fontSize:13.5,color:'#6a6a62',lineHeight:1.5}}>{confirm.msg}</div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={() => setConfirm(null)}>Cancelar</button>
              <button className="btn btn-red" onClick={confirmYes}>Eliminar</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Cambiar de ubicación */}
      {modal === 'mover' && selA && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-sm" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Cambiar de ubicación</div>
              <button className="modal-close" onClick={closeModal}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <div style={{fontSize:13,color:'#8a8a82'}}>{selA.name} <span className="mono">· {selA.code}</span></div>
              <div style={{fontSize:12,background:'#F5F5F0',border:'1px solid #E0E0DA',borderRadius:6,padding:'8px 12px',color:'#6a6a62'}}>
                Ubicación actual: <b style={{color:'#1a1a1a'}}>{selA.ubic||'—'}</b>
              </div>
              <div className="form-group">
                <label className="field-label">Cantidad a mover por talle</label>
                <div style={{border:'1px solid #E7E7E3',borderRadius:8,overflow:'hidden'}}>
                  <div style={{display:'grid',gridTemplateColumns:'56px 1fr 84px',background:'#FAFAF8',padding:'7px 12px',borderBottom:'1px solid #E7E7E3'}}>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:.5}}>TALLE</div>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:.5}}>STOCK</div>
                    <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:.5,textAlign:'center'}}>MOVER</div>
                  </div>
                  {selA.sizes.map(s => (
                    <div key={s.talle} style={{display:'grid',gridTemplateColumns:'56px 1fr 84px',gap:6,padding:'8px 12px',borderBottom:'1px solid #F0F0EC',alignItems:'center'}}>
                      <div style={{fontWeight:700,fontSize:13.5}}>{s.talle}</div>
                      <div style={{fontSize:13,color:'#6a6a62'}}>{s.qty} u.</div>
                      <input type="number" min="0" max={s.qty} className="field-input"
                        style={{height:34,textAlign:'center',padding:'0 6px',fontSize:13}}
                        value={mv.qtys[s.talle]||''}
                        onChange={e => setMv(p => ({...p, qtys:{...p.qtys,[s.talle]:e.target.value}}))}
                        placeholder="0"
                      />
                    </div>
                  ))}
                </div>
              </div>
              <div className="form-group">
                <label className="field-label">Ubicación destino</label>
                <div style={{display:'flex',alignItems:'center',gap:10}}>
                  <select className="field-input" style={{flex:1}} value={mv.estante} onChange={e => setMv(p=>({...p,estante:e.target.value}))}>
                    {ESTANTES.map(o => <option key={o} value={o}>{o}</option>)}
                  </select>
                  {!SIN_ALTURA.includes(mv.estante) && <>
                  <span style={{fontSize:12,color:'#8a8a82',whiteSpace:'nowrap'}}>Altura</span>
                  <select className="field-input" style={{flex:1}} value={mv.altura} onChange={e => setMv(p=>({...p,altura:e.target.value}))}>
                    {ALTURAS.map(o => <option key={o} value={o}>{o}</option>)}
                  </select>
                  </>}
                </div>
                <div style={{marginTop:6,fontSize:12,color:'#8a8a82'}}>Destino: <b style={{color:'#1a1a1a'}}>{SIN_ALTURA.includes(mv.estante) ? mv.estante : mv.estante + mv.altura}</b></div>
              </div>
            </div>
            <div className="modal-footer">
              <button className="btn btn-ghost" onClick={closeModal}>Cancelar</button>
              <button className="btn btn-dark" onClick={mvConfirm}>Confirmar movimiento</button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Gestión de usuarios */}
      {modal === 'usuarios' && (
        <div className="modal-backdrop" onClick={closeModal}>
          <div className="modal modal-md" onClick={e=>e.stopPropagation()}>
            <div className="modal-header">
              <div className="modal-title">Gestión de usuarios <span style={{fontSize:14,fontWeight:400,color:'#8a8a82',marginLeft:6}}>({userMgmt.list.length})</span></div>
              <button className="modal-close" onClick={closeModal}>✕</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:16}}>
              <div>
                <div style={{fontSize:12,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginBottom:10}}>USUARIOS ACTIVOS</div>
                {userMgmt.list.map(u => (
                  <div key={u.username} style={{padding:'12px 0',borderBottom:'1px solid #F0F0EC'}}>
                    <div style={{display:'flex',alignItems:'center',gap:12}}>
                      <div className="avatar" style={{flexShrink:0}}>{ini(u.displayName||u.username)}</div>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontWeight:700,fontSize:13.5}}>{u.displayName||u.username}</div>
                        <div style={{fontSize:11.5,color:'#8a8a82'}}>{u.email||u.username}</div>
                        {(u.cargo||u.categoria||u.division) && (
                          <div style={{fontSize:11.5,color:'#8a8a82'}}>
                            {u.cargo||''}
                            {u.categoria ? <span style={{marginLeft:6,background:'#F0F0EC',borderRadius:4,padding:'1px 6px',fontSize:11}}>{u.categoria}</span> : null}
                            {u.division ? <span style={{marginLeft:4,background:'#E8F0FE',borderRadius:4,padding:'1px 6px',fontSize:11,color:'#1a56db'}}>{u.division}</span> : null}
                          </div>
                        )}
                        {u.telefono && <div style={{fontSize:11.5,color:'#8a8a82'}}>{u.telefono}</div>}
                      </div>
                      <span style={{background:u.role==='admin'?'#121212':u.role==='solo-vista'?'#FFF4E6':'#EDF7F2',color:u.role==='admin'?'#f2cb12':u.role==='solo-vista'?'#c2560a':'#2e9b5e',border:'1px solid '+(u.role==='admin'?'#3a3a3a':u.role==='solo-vista'?'#e8834a':'#2e9b5e'),borderRadius:5,padding:'2px 8px',fontSize:11,fontWeight:700,flexShrink:0}}>{ROLE_LABELS[u.role]||'Receptor'}</span>
                      {u.username === session && <span className="badge gray">Vos</span>}
                      {isAdmin && u.username !== session && <button className="btn-del" onClick={()=>deleteUser(u.username)}>✕</button>}
                    </div>
                    {isAdmin && u.username !== session && (
                      <div style={{display:'flex',gap:6,marginTop:8,paddingLeft:42,flexWrap:'wrap'}}>
                        {ROLE_OPTIONS.map(([v,label]) => (
                          <button key={v} onClick={()=>{
                            const list = userMgmt.list.map(x => x.username===u.username?{...x,role:v}:x)
                            saveUsers(list)
                            setUserMgmt(p=>({...p,list}))
                          }} style={{padding:'4px 12px',borderRadius:5,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:11.5,background:u.role===v?'#f2cb12':'#F5F5F0',borderColor:u.role===v?'#e6be00':'#E0E0DA',color:u.role===v?'#121212':'#8a8a82'}}>
                            {label}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                ))}
              </div>
              <div style={{borderTop:'1px solid #E7E7E3',paddingTop:16}}>
                <div style={{fontSize:12,fontWeight:700,color:'#8a8a82',letterSpacing:'.04em',marginBottom:10}}>AGREGAR USUARIO</div>
                <div style={{display:'flex',flexDirection:'column',gap:10,marginBottom:10}}>
                  <div className="form-group">
                    <label className="field-label">Correo</label>
                    <input className="field-input" type="email" value={userMgmt.newUser} onChange={e=>setUserMgmt(p=>({...p,newUser:e.target.value,err:''}))} placeholder="nombre@capenarol.com.uy" />
                    <div style={{fontSize:11.5,color:'#8a8a82',marginTop:4}}>Después la persona entra a Registrarse con este correo y elige su contraseña. Ingresa con el rol que le des acá.</div>
                  </div>
                  <div className="form-group">
                    <label className="field-label">Nombre completo</label>
                    <input className="field-input" value={userMgmt.newDisplayName||''} onChange={e=>setUserMgmt(p=>({...p,newDisplayName:e.target.value,err:''}))} placeholder="Ej. Juan Pérez" />
                  </div>
                  {isAdmin && (
                  <div className="form-group">
                    <label className="field-label">Rol</label>
                    <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
                      {ROLE_OPTIONS.map(([v,label]) => (
                        <button key={v} style={{flex:'1 1 auto',minWidth:110,padding:'8px 0',borderRadius:6,border:'1px solid',cursor:'pointer',fontWeight:700,fontSize:13,
                          background:(userMgmt.newRole||'receptor')===v?'#f2cb12':'#F5F5F0',
                          borderColor:(userMgmt.newRole||'receptor')===v?'#e6be00':'#E0E0DA',
                          color:(userMgmt.newRole||'receptor')===v?'#121212':'#8a8a82'}}
                          onClick={() => setUserMgmt(p=>({...p,newRole:v}))}>
                          {label}
                        </button>
                      ))}
                    </div>
                  </div>
                  )}
                </div>
                {userMgmt.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600,marginBottom:8}}>{userMgmt.err}</div>}
                <button className="btn btn-dark" onClick={addUser}>+ Agregar usuario</button>
              </div>
            </div>
          </div>
        </div>
      )}

      {rechazarModal.delId !== null && (
        <div className="modal-overlay" onClick={() => setRechazarModal({ delId: null, motivo: '' })}>
          <div className="modal-box" onClick={e => e.stopPropagation()} style={{maxWidth:420}}>
            <div className="modal-header">
              <div className="modal-title">Motivo de rechazo</div>
              <button className="modal-close" onClick={() => setRechazarModal({ delId: null, motivo: '' })}>×</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <p style={{margin:0,fontSize:13.5,color:'#6a6a62'}}>Explicá brevemente por qué rechazás esta entrega.</p>
              <div className="form-group">
                <label className="field-label">Motivo</label>
                <textarea
                  className="field-input"
                  rows={3}
                  style={{resize:'vertical',fontFamily:'inherit'}}
                  placeholder="Ej: Talle incorrecto, artículo dañado…"
                  value={rechazarModal.motivo}
                  onChange={e => setRechazarModal(p => ({...p, motivo: e.target.value}))}
                />
              </div>
              {!rechazarModal.motivo.trim() && (
                <div style={{fontSize:12,color:'#8a8a82'}}>El motivo es obligatorio para rechazar.</div>
              )}
              <div style={{display:'flex',gap:10}}>
                <button className="btn btn-ghost" style={{flex:1}} onClick={() => setRechazarModal({ delId: null, motivo: '' })}>Cancelar</button>
                <button
                  style={{flex:1,padding:'10px 0',borderRadius:8,border:'none',cursor: rechazarModal.motivo.trim() ? 'pointer':'not-allowed',fontWeight:700,fontSize:14,background: rechazarModal.motivo.trim() ? '#C2473D':'#e0a09a',color:'#fff'}}
                  onClick={() => { if(rechazarModal.motivo.trim()) receptorRechazar(rechazarModal.delId, rechazarModal.motivo.trim()) }}
                >✕ Rechazar entrega</button>
              </div>
            </div>
          </div>
        </div>
      )}

      {modal === 'cambiar-pass' && (
        <div className="modal-overlay" onClick={closeModal}>
          <div className="modal-box" onClick={e=>e.stopPropagation()} style={{maxWidth:400}}>
            <div className="modal-header">
              <div className="modal-title">Cambiar contraseña</div>
              <button className="modal-close" onClick={closeModal}>✕</button>
            </div>
            <div className="modal-body" style={{display:'flex',flexDirection:'column',gap:14}}>
              <div className="form-group">
                <label className="field-label">CONTRASEÑA ACTUAL</label>
                <input className="field-input" type="password" value={changePassForm.current} onChange={e=>setChangePassForm(p=>({...p,current:e.target.value,err:''}))} placeholder="••••••••" />
              </div>
              <div className="form-group">
                <label className="field-label">NUEVA CONTRASEÑA</label>
                <input className="field-input" type="password" value={changePassForm.newPass} onChange={e=>setChangePassForm(p=>({...p,newPass:e.target.value,err:''}))} placeholder="Mín. 6 caracteres" />
              </div>
              <div className="form-group">
                <label className="field-label">REPETIR NUEVA CONTRASEÑA</label>
                <input className="field-input" type="password" value={changePassForm.newPass2} onChange={e=>setChangePassForm(p=>({...p,newPass2:e.target.value,err:''}))} placeholder="••••••••" />
              </div>
              {changePassForm.err && <div style={{fontSize:12.5,color:'#C2473D',fontWeight:600}}>{changePassForm.err}</div>}
              <button className="btn btn-dark" style={{width:'100%',justifyContent:'center',height:42}} onClick={doChangePass}>Guardar contraseña</button>
            </div>
          </div>
        </div>
      )}

      {/* Lightbox foto */}
      {photoPreview && (() => {
        const { photos, name, idx } = photoPreview
        const total = photos.length
        const prev = () => setPhotoPreview(p => ({...p, idx:(p.idx-1+total)%total}))
        const next = () => setPhotoPreview(p => ({...p, idx:(p.idx+1)%total}))
        return (
          <div onClick={() => setPhotoPreview(null)} style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.80)',zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center',padding:24}}>
            <div onClick={e=>e.stopPropagation()} style={{background:'#fff',borderRadius:12,overflow:'hidden',maxWidth:640,width:'100%',boxShadow:'0 8px 40px rgba(0,0,0,0.4)'}}>
              <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'12px 16px',borderBottom:'1px solid #E7E7E3'}}>
                <div style={{fontWeight:700,fontSize:14,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{name}{total>1 ? ` · ${idx+1}/${total}` : ''}</div>
                <button onClick={() => setPhotoPreview(null)} style={{background:'none',border:'none',fontSize:20,cursor:'pointer',color:'#8a8a82',flexShrink:0}}>✕</button>
              </div>
              <div style={{padding:16,display:'flex',alignItems:'center',gap:10}}>
                {total > 1 && <button onClick={prev} style={{flexShrink:0,width:32,height:32,borderRadius:'50%',border:'1px solid #E0E0DA',background:'#F5F5F0',cursor:'pointer',fontSize:16}}>‹</button>}
                <div style={{flex:1,display:'flex',justifyContent:'center'}}>
                  <img src={photos[idx]} alt={`${name} ${idx+1}`} style={{maxWidth:'100%',maxHeight:'70vh',borderRadius:8,objectFit:'contain'}} />
                </div>
                {total > 1 && <button onClick={next} style={{flexShrink:0,width:32,height:32,borderRadius:'50%',border:'1px solid #E0E0DA',background:'#F5F5F0',cursor:'pointer',fontSize:16}}>›</button>}
              </div>
              {total > 1 && (
                <div style={{display:'flex',gap:6,justifyContent:'center',padding:'0 16px 14px'}}>
                  {photos.map((_,i) => <div key={i} onClick={()=>setPhotoPreview(p=>({...p,idx:i}))} style={{width:8,height:8,borderRadius:'50%',background:i===idx?'#121212':'#D0D0C8',cursor:'pointer'}} />)}
                </div>
              )}
            </div>
          </div>
        )
      })()}

      {/* Carrito de entrega — panel flotante */}
      {cartLines.length > 0 && !cartPickerCode && (
        <div style={{position:'fixed',bottom:24,right:24,width:300,background:'#fff',borderRadius:12,boxShadow:'0 8px 32px rgba(0,0,0,.18)',border:'1px solid #E8E8E0',zIndex:300,overflow:'hidden'}}>
          <div style={{background:'#121212',color:'#f2cb12',padding:'11px 16px',fontWeight:700,fontSize:13,display:'flex',justifyContent:'space-between',alignItems:'center'}}>
            <span>Entrega múltiple · {cartLines.reduce((s,l)=>s+l.qty,0)} unidades</span>
            <button onClick={() => setCartLines([])} title="Descartar" style={{background:'none',border:'none',color:'#f2cb12',cursor:'pointer',fontSize:20,lineHeight:1,padding:0}}>×</button>
          </div>
          <div style={{maxHeight:220,overflowY:'auto'}}>
            {cartLines.map((l,i) => (
              <div key={i} style={{display:'flex',alignItems:'center',gap:10,padding:'9px 14px',borderBottom:'1px solid #F0F0EC'}}>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{fontWeight:600,fontSize:13,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{l.name}</div>
                  <div style={{fontSize:11.5,color:'#8a8a82'}}>Talle {l.talle}</div>
                </div>
                <div style={{fontWeight:700,fontSize:13,fontFamily:'IBM Plex Mono,monospace'}}>×{l.qty}</div>
                <button onClick={() => setCartLines(p=>p.filter((_,j)=>j!==i))} style={{background:'none',border:'none',color:'#C2473D',fontSize:18,cursor:'pointer',padding:0,lineHeight:1}}>×</button>
              </div>
            ))}
          </div>
          <div style={{padding:'12px 14px',borderTop:'1px solid #E8E8E0'}}>
            <button onClick={openCartConfirm} style={{width:'100%',background:'#f2cb12',color:'#121212',border:'none',borderRadius:7,padding:'10px',fontWeight:700,fontSize:13,cursor:'pointer'}}>
              Completar entrega →
            </button>
          </div>
        </div>
      )}

      {/* Picker de talle/cantidad para el carrito */}
      {cartPickerCode && (() => {
        const artsForCode = db.articles.filter(a => a.code === cartPickerCode)
        const artName = artsForCode[0]?.name || cartPickerCode
        const entriesWithStock = artsForCode.filter(a => a.sizes.reduce((s,z) => s+z.qty, 0) > 0)
        const needsUbic = entriesWithStock.length > 1
        const relevantArts = needsUbic && cartPickerUbic ? artsForCode.filter(a => a.ubic === cartPickerUbic) : (needsUbic ? [] : artsForCode)
        const sizeMap = {}
        relevantArts.forEach(a => a.sizes.forEach(s => { sizeMap[s.talle] = (sizeMap[s.talle] || 0) + s.qty }))
        const tallesConStock = Object.entries(sizeMap).filter(([,q]) => q > 0).map(([t]) => t)
        const ubicsConStock = entriesWithStock.map(a => a.ubic).filter(Boolean)
        return (
          <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.45)',zIndex:400,display:'flex',alignItems:'center',justifyContent:'center'}} onClick={() => { setCartPickerCode(null); setCartPickerUbic('') }}>
            <div style={{background:'#fff',borderRadius:12,padding:24,width:320,boxShadow:'0 8px 32px rgba(0,0,0,.22)'}} onClick={e=>e.stopPropagation()}>
              <div style={{fontWeight:700,fontSize:15,marginBottom:3}}>{artName}</div>
              <div style={{fontSize:11.5,color:'#8a8a82',marginBottom:18,fontFamily:'IBM Plex Mono,monospace'}}>{cartPickerCode}</div>
              {needsUbic && (<>
                <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.05em',marginBottom:8}}>UBICACIÓN</div>
                <div style={{display:'flex',gap:6,flexWrap:'wrap',marginBottom:18}}>
                  {ubicsConStock.map(u => (
                    <button key={u} onClick={() => { setCartPickerUbic(u); setCartPickerTalle('') }}
                      style={{padding:'6px 13px',borderRadius:6,border:'1.5px solid',cursor:'pointer',fontWeight:700,fontSize:12,
                        background: cartPickerUbic===u ? '#121212' : '#F5F5F0',
                        color: cartPickerUbic===u ? '#f2cb12' : '#5a5a52',
                        borderColor: cartPickerUbic===u ? '#121212' : '#E0E0DA'}}>
                      {u}
                    </button>
                  ))}
                </div>
              </>)}
              {(!needsUbic || cartPickerUbic) && (<>
                <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.05em',marginBottom:8}}>TALLE</div>
                {tallesConStock.length > 0
                  ? <div style={{display:'flex',gap:6,flexWrap:'wrap',marginBottom:18}}>
                      {tallesConStock.map(t => (
                        <button key={t} onClick={() => setCartPickerTalle(t)}
                          style={{padding:'6px 13px',borderRadius:6,border:'1.5px solid',cursor:'pointer',fontWeight:700,fontSize:12.5,
                            background: cartPickerTalle===t ? '#121212' : '#F5F5F0',
                            color: cartPickerTalle===t ? '#f2cb12' : '#5a5a52',
                            borderColor: cartPickerTalle===t ? '#121212' : '#E0E0DA'}}>
                          {t} <span style={{fontWeight:400,fontSize:10.5,opacity:.7}}>({sizeMap[t]})</span>
                        </button>
                      ))}
                    </div>
                  : <div style={{color:'#C2473D',fontSize:13,marginBottom:18}}>Sin stock disponible.</div>
                }
                <div style={{fontSize:11,fontWeight:700,color:'#8a8a82',letterSpacing:'.05em',marginBottom:8}}>CANTIDAD</div>
                <input type="number" min="1" className="field-input" value={cartPickerQty}
                  onChange={e => setCartPickerQty(e.target.value)}
                  onKeyDown={e => e.key==='Enter' && addToCart()}
                  placeholder="Cantidad" style={{marginBottom:18}} autoFocus />
              </>)}
              <div style={{display:'flex',gap:8}}>
                <button onClick={() => { setCartPickerCode(null); setCartPickerUbic('') }} style={{flex:1,padding:'9px',border:'1px solid #E0E0DA',borderRadius:6,background:'#F5F5F0',color:'#5a5a52',fontWeight:600,fontSize:13,cursor:'pointer'}}>Cancelar</button>
                <button onClick={addToCart} disabled={!cartPickerTalle||!cartPickerQty||(needsUbic&&!cartPickerUbic)}
                  style={{flex:2,padding:'9px',border:'none',borderRadius:6,fontWeight:700,fontSize:13,cursor:'pointer',
                    background: cartPickerTalle&&cartPickerQty&&(!needsUbic||cartPickerUbic) ? '#f2cb12' : '#EDE9D2',
                    color: cartPickerTalle&&cartPickerQty&&(!needsUbic||cartPickerUbic) ? '#121212' : '#a89e6a'}}>
                  Agregar a entrega múltiple
                </button>
              </div>
            </div>
          </div>
        )
      })()}


      {/* Toast */}
      {toast && (
        <div className="toast">
          <span className="toast-dot"/>
          {toast}
        </div>
      )}
    </div>
  )
}
