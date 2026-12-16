/**
 * Script de migración: crea todos los usuarios del sistema en Supabase Auth.
 * Requiere SUPABASE_SERVICE_KEY en .env.local
 * Uso: node migrate_usuarios.mjs
 */
import { createClient } from '@supabase/supabase-js'
import { readFileSync } from 'fs'
import { resolve } from 'path'
import { fileURLToPath } from 'url'
import { dirname } from 'path'

const __dirname = dirname(fileURLToPath(import.meta.url))

// Leer .env.local desde el directorio del proyecto (arriba del scratchpad)
const projectDir = 'C:/Users/edominguez/OneDrive - CLUB ATLÉTICO PEÑAROL/Escritorio/Indumentaria stock'
const envPath = resolve(projectDir, '.env.local')

const envContent = readFileSync(envPath, 'utf8')
const env = {}
for (const line of envContent.split('\n')) {
  const [key, ...rest] = line.split('=')
  if (key && rest.length) env[key.trim()] = rest.join('=').trim().replace(/^"|"$/g, '')
}

const SUPABASE_URL = env['VITE_SUPABASE_URL']
const SERVICE_KEY = env['SUPABASE_SERVICE_KEY']

if (!SUPABASE_URL || !SERVICE_KEY) {
  console.error('ERROR: Falta SUPABASE_SERVICE_KEY en .env.local')
  console.error('Agregá: SUPABASE_SERVICE_KEY=eyJ...')
  process.exit(1)
}

const supabase = createClient(SUPABASE_URL, SERVICE_KEY, {
  auth: { autoRefreshToken: false, persistSession: false }
})

console.log('Conectando a Supabase...')

// Leer usuarios actuales de row 2
// Test auth admin access first
const { data: testData, error: testError } = await supabase.auth.admin.listUsers({ perPage: 1 })
if (testError) {
  console.error('ERROR: No se puede conectar con service key:', JSON.stringify(testError))
  process.exit(1)
}
console.log(`Auth Admin OK — ${testData.total_count ?? '?'} usuarios en Supabase Auth actualmente`)

const { data: row2, error: readError } = await supabase
  .from('deposito_state')
  .select('deliveries')
  .eq('id', 2)
  .single()

if (readError) {
  console.error('ERROR leyendo usuarios de Supabase:', JSON.stringify(readError))
  process.exit(1)
}

const users = row2?.deliveries || []
console.log(`${users.length} usuarios encontrados en Supabase`)

// Filtrar usuario inválido
const cleanUsers = users.filter(u => u.username !== '098964904')
const removed = users.length - cleanUsers.length
if (removed > 0) console.log(`Saltando ${removed} usuario(s) inválido(s) (098964904)`)

let ok = 0, errors = 0

for (const user of cleanUsers) {
  const isCompras = user.username === 'compras'
  const email = isCompras ? 'compras@deposito.internal' : user.username

  if (!email.includes('@')) {
    console.log(`  SKIP: "${user.username}" — no tiene formato de email`)
    continue
  }

  const { data, error } = await supabase.auth.admin.createUser({
    email,
    password: user.password,
    email_confirm: true,  // Confirma automáticamente, no envía email
    user_metadata: {
      username: user.username,
      role: user.role || 'receptor',
      displayName: user.displayName || user.username,
      cargo: user.cargo || '',
      categoria: user.categoria || '',
      division: user.division || '',
      telefono: user.telefono || '',
    }
  })

  if (error) {
    if (error.message.includes('already been registered') || error.message.includes('already exists')) {
      console.log(`  YA EXISTE: ${user.username}`)
      ok++
    } else {
      console.log(`  ERROR: ${user.username} — ${error.message}`)
      errors++
    }
  } else {
    console.log(`  OK: ${user.displayName || user.username} → ${email}`)
    ok++
  }
}

console.log('\n--- RESULTADO ---')
console.log(`OK: ${ok}  |  Errores: ${errors}`)

// Eliminar usuario inválido de row 2 y quitar contraseñas
const sanitizedUsers = cleanUsers.map(({ password: _pw, ...rest }) => rest)

const { error: saveError } = await supabase
  .from('deposito_state')
  .update({ deliveries: sanitizedUsers })
  .eq('id', 2)

if (saveError) {
  console.error('ERROR limpiando Supabase row 2:', saveError.message)
} else {
  console.log('Contraseñas eliminadas de Supabase row 2 (usuario 098964904 borrado)')
}

console.log('\nMIGRACIÓN COMPLETADA')
console.log('Ahora hacé push del código actualizado.')
