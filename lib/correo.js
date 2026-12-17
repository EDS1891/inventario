import nodemailer from 'nodemailer'

const limpiarEnv = s => (s || '').replace(/^\uFEFF/, '').trim()

// Texto seguro para poner en un mail: sin etiquetas HTML ni saltos de línea
export const limpio = (s, max = 300) => String(s ?? '').replace(/[<>]/g, '').replace(/[\r\n]+/g, ' ').trim().slice(0, max)
export const limpiarLineas = lines => (Array.isArray(lines) ? lines : []).slice(0, 100)
  .map(l => ({ name: limpio(l?.name), talle: limpio(l?.talle, 30), qty: limpio(l?.qty, 10) }))

// Datos del que llama y lista de usuarios. null si no inició sesión o no es usuario activo:
// la consulta va con su propia sesión, así que deciden las reglas de la base.
export async function quienLlama(req) {
  const token = (req.headers.authorization || '').replace(/^Bearer\s+/i, '')
  if (!token) return null
  const url = limpiarEnv(process.env.VITE_SUPABASE_URL)
  const headers = { apikey: limpiarEnv(process.env.VITE_SUPABASE_ANON_KEY), Authorization: `Bearer ${token}`, 'Content-Type': 'application/json', 'Accept-Profile': 'public', 'Content-Profile': 'public' }
  const pedir = async (ruta, opciones) => {
    const r = await fetch(url + '/rest/v1/' + ruta, { headers, ...opciones })
    return r.ok ? r.json() : null
  }
  const username = await pedir('rpc/ind_username', { method: 'POST', body: '{}' })
  if (!username) return null
  const filas = await pedir('deposito_state?id=eq.2&select=deliveries')
  const usuarios = filas?.[0]?.deliveries || []
  const yo = usuarios.find(u => String(u.username).toLowerCase() === username)
  return yo ? { yo, usuarios } : null
}

// Solo se manda mail a usuarios de la app
export function correoDeUsuario(usuarios, to) {
  const buscado = String(to || '').trim().toLowerCase()
  if (!buscado.includes('@')) return null
  return usuarios.some(u => [u.username, u.email].some(x => String(x || '').toLowerCase() === buscado)) ? buscado : null
}

export function enviar(mensaje) {
  return nodemailer.createTransport({
    host: 'smtp.office365.com',
    port: 587,
    secure: false,
    requireTLS: true,
    auth: { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS },
  }).sendMail({ from: '"Indumentaria Peñarol" <edominguez@capenarol.com.uy>', ...mensaje })
}
