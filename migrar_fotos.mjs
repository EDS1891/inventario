/**
 * Pasa las fotos guardadas dentro de deposito_state a Supabase Storage y deja en su
 * lugar el enlace. No elimina datos ni fotos.
 *
 *   node migrar_fotos.mjs             simulación: guarda el respaldo y muestra qué haría
 *   node migrar_fotos.mjs --aplicar   hace la migración
 *
 * Pasos: respaldo completo en respaldos/ > subir fotos > descargar cada una y compararla
 * con la original > comprobar que solo cambian las fotos > actualizar, únicamente si nadie
 * guardó en el medio > releer y comprobar. Si algo no coincide, se detiene.
 */
import { createClient } from '@supabase/supabase-js'
import { readFileSync, writeFileSync, mkdirSync } from 'fs'
import { createHash } from 'crypto'
import { isDeepStrictEqual } from 'util'

const BUCKET = 'indumentaria-fotos'
const FILAS = [1, 3]
const aplicar = process.argv.includes('--aplicar')
const salir = (msg) => { console.error('\nDETENIDO: ' + msg); process.exit(1) }
const mb = (x) => (Buffer.byteLength(JSON.stringify(x)) / 1048576).toFixed(2) + ' MB'
const sha = (b) => createHash('sha256').update(b).digest('hex')

const env = Object.fromEntries(
  readFileSync(new URL('.env.local', import.meta.url), 'utf8').replace(/^﻿/, '').split(/\r?\n/)
    .filter(l => l.includes('=') && !l.startsWith('#'))
    .map(l => [l.slice(0, l.indexOf('=')).trim(), l.slice(l.indexOf('=') + 1).trim().replace(/^"|"$/g, '').replace(/﻿/g, '')])
)
const supabase = createClient(env.VITE_SUPABASE_URL, env.SUPABASE_SERVICE_KEY, { auth: { persistSession: false } })

// 1. Leer y respaldar todas las filas completas
const { data: filas, error } = await supabase.from('deposito_state').select('*').order('id')
if (error) salir('no se pudo leer la base: ' + error.message)
if (!FILAS.every(id => filas.some(f => f.id === id))) salir('faltan filas en la base')
const dir = new URL('respaldos/', import.meta.url)
mkdirSync(dir, { recursive: true })
const archivo = new URL(`deposito_state_${new Date().toISOString().replace(/[:.]/g, '-')}.json`, dir)
writeFileSync(archivo, JSON.stringify(filas))
if (!isDeepStrictEqual(JSON.parse(readFileSync(archivo, 'utf8')), filas)) salir('el respaldo no coincide con los datos')
console.log(`Respaldo verificado: ${filas.length} filas, ${mb(filas)} > respaldos/${archivo.pathname.split('/').pop()}`)

// 2. Buscar fotos y preparar los datos nuevos
const fotos = new Map() // texto original -> { bytes, tipo, url }
const reemplazar = (v) => {
  if (typeof v === 'string') {
    if (!v.startsWith('data:image/')) return v
    if (!fotos.has(v)) {
      const m = v.match(/^data:(image\/(jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/)
      if (!m) salir('hay una foto con un formato no previsto: ' + v.slice(0, 40))
      const bytes = Buffer.from(m[3], 'base64')
      if (bytes.length < 100) salir('hay una foto vacía o dañada')
      const path = `${sha(bytes)}.${m[2] === 'jpeg' ? 'jpg' : m[2]}`
      fotos.set(v, { bytes, tipo: m[1], path, url: supabase.storage.from(BUCKET).getPublicUrl(path).data.publicUrl })
    }
    return fotos.get(v).url
  }
  if (Array.isArray(v)) return v.map(reemplazar)
  if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, reemplazar(x)]))
  return v
}
const cambios = filas.filter(f => FILAS.includes(f.id)).map(f => ({ id: f.id, updated_at: f.updated_at, antes: f.articles, despues: reemplazar(f.articles) }))

// 3. Comprobar que, volviendo a poner las fotos, los datos quedan idénticos
const porUrl = new Map([...fotos].map(([orig, f]) => [f.url, orig]))
const restaurar = (v) => typeof v === 'string' ? (porUrl.get(v) ?? v)
  : Array.isArray(v) ? v.map(restaurar)
  : v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, restaurar(x)])) : v
for (const c of cambios) {
  if (!isDeepStrictEqual(restaurar(c.despues), c.antes)) salir(`la fila ${c.id} cambiaría algo más que las fotos`)
  console.log(`Fila ${c.id}: ${c.antes.length} artículos, ${mb(c.antes)} > ${mb(c.despues)} (solo cambian las fotos)`)
}
console.log(`Fotos distintas: ${fotos.size}, ${([...fotos.values()].reduce((s, f) => s + f.bytes.length, 0) / 1048576).toFixed(2)} MB`)

if (!aplicar) { console.log('\nSIMULACIÓN: no se modificó nada en Supabase.'); process.exit(0) }
if (!fotos.size) { console.log('\nNo hay fotos para migrar.'); process.exit(0) }

// 4. Subir y verificar cada foto
let n = 0
for (const f of fotos.values()) {
  const { error: e } = await supabase.storage.from(BUCKET).upload(f.path, f.bytes, { contentType: f.tipo, cacheControl: '31536000' })
  if (e && String(e.statusCode) !== '409' && !/already exists/i.test(e.message)) salir(`no se pudo subir una foto: ${e.message}. Los datos no se tocaron.`)
  const r = await fetch(f.url)
  if (!r.ok || sha(Buffer.from(await r.arrayBuffer())) !== sha(f.bytes)) salir('una foto subida no coincide con la original. Los datos no se tocaron.')
  if (++n % 25 === 0 || n === fotos.size) console.log(`Fotos subidas y verificadas: ${n}/${fotos.size}`)
}

// 5. Actualizar cada fila solo si nadie guardó desde la lectura
for (const c of cambios) {
  if (isDeepStrictEqual(c.antes, c.despues)) continue
  const { data: ok, error: e } = await supabase.from('deposito_state')
    .update({ articles: c.despues, updated_at: new Date().toISOString() })
    .eq('id', c.id).eq('updated_at', c.updated_at).select('id')
  if (e) salir(`fila ${c.id}: ${e.message}`)
  if (!ok.length) salir(`alguien guardó cambios en la fila ${c.id} mientras tanto: no se tocó. Volvé a ejecutar el script.`)
  const { data: f, error: e2 } = await supabase.from('deposito_state').select('*').eq('id', c.id).single()
  if (e2) salir(`fila ${c.id} actualizada, pero no se pudo releer: ${e2.message}`)
  const orig = filas.find(x => x.id === c.id)
  const igual = isDeepStrictEqual({ ...f, articles: restaurar(f.articles), updated_at: 0 }, { ...orig, updated_at: 0 })
  if (!igual) salir(`la fila ${c.id} no quedó como se esperaba (o alguien guardó recién). El respaldo está en respaldos/.`)
  console.log(`Fila ${c.id} actualizada y verificada.`)
}
console.log('\nLISTO. No se eliminó ningún dato.')
