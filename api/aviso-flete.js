import { enviar } from '../lib/correo.js'

// Aviso de la app de fletes (fletespenarol.vercel.app): cuando Marcelo Maeso registra un viaje nuevo, manda un correo.
// Está acá porque esta app ya tiene configurada la cuenta de correo. Las dos apps usan la misma base de Supabase.
// Todo se consulta con la sesión de quien llama: solo funciona para Marcelo y para un viaje suyo recién cargado.
// Llega como texto plano con { id, token } para que el navegador no tenga que hacer una consulta previa (CORS).

const DESTINO = 'edominguez@capenarol.com.uy'
const APP = 'https://fletespenarol.vercel.app'
const MARCELO = { usuario: 'marcelo maeso', email: 'marcelo.maeso@flete.internal' }
const RECIENTE_MS = 30 * 60 * 1000

const env = (k) => (process.env[k] || '').replace(/^\uFEFF/, '').trim()
const texto = (s, max = 500) => String(s ?? '').replace(/[\r\n]+/g, ' ').trim().slice(0, max)
const html = (s) => texto(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const pesos = (n) => n == null || n === '' ? '—' : '$' + Number(n).toLocaleString('es-UY', { maximumFractionDigits: 2 })
const fecha = (f) => f ? String(f).split('-').reverse().join('/') : '—'
const hora = (h) => h ? String(h).slice(0, 5) : ''

export function armarAviso(v, lugares) {
  const nombre = (p) => typeof p === 'string' ? (lugares.find(l => l.id === p)?.nombre || 'Lugar') : (p?.nombre || 'Lugar')
  const recorrido = (v.paradas || []).map(nombre)
  const horario = [hora(v.hora_salida), hora(v.hora_fin)].filter(Boolean).join(' a ')
  const filas = [
    ['Fecha', fecha(v.fecha)],
    ...(horario ? [['Horario', horario]] : []),
    ['Vehículo', v.vehiculo || '—'],
    ['Recorrido', recorrido.join(' → ') || '—'],
    ...(v.km_real ? [['Km', `${Number(v.km_real).toLocaleString('es-UY', { maximumFractionDigits: 1 })} km`]] : []),
    ['Costo', pesos(v.costo_real)],
    ...(v.descripcion ? [['Descripción', v.descripcion]] : []),
  ]
  const asunto = texto(`Nuevo flete de Marcelo Maeso: ${fecha(v.fecha)}${v.vehiculo ? ` · ${v.vehiculo}` : ''} · ${pesos(v.costo_real)}`, 200)
  return {
    from: '"Fletes Peñarol" <edominguez@capenarol.com.uy>',
    to: DESTINO,
    subject: asunto,
    text: `Marcelo Maeso registró un flete nuevo.\n\n${filas.map(([k, x]) => `${k}: ${texto(x)}`).join('\n')}\n\nVer en la app: ${APP}`,
    html: `<div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto">
  <div style="background:#121212;padding:22px;text-align:center;color:#FFD200;font-weight:bold;font-size:18px;letter-spacing:1px">FLETES PEÑAROL</div>
  <div style="padding:24px;background:#fff;border:1px solid #e0e0e0">
    <p style="margin:0 0 16px;font-size:15px">Marcelo Maeso registró un flete nuevo.</p>
    <table style="font-size:14px;width:100%;border-collapse:collapse;background:#f8f8f8;border:1px solid #e0e0e0">
${filas.map(([k, x]) => `      <tr><td style="color:#777;padding:8px 12px;vertical-align:top;white-space:nowrap">${k}</td><td style="padding:8px 12px${k === 'Costo' ? ';font-weight:bold' : ''}">${html(x)}</td></tr>`).join('\n')}
    </table>
    <a href="${APP}" style="display:inline-block;margin-top:20px;background:#FFD200;color:#121212;font-weight:bold;padding:12px 26px;border-radius:6px;text-decoration:none;font-size:14px">Ver en la app</a>
  </div>
</div>`,
  }
}

export default async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', APP)
  if (req.method !== 'POST') return res.status(405).json({ error: 'Método no permitido' })
  const datos = typeof req.body === 'object' && req.body ? req.body : (() => { try { return JSON.parse(req.body || '{}') } catch { return {} } })()
  const id = datos.id, token = typeof datos.token === 'string' ? datos.token : ''
  if (!token || !/^[0-9a-f-]{36}$/i.test(String(id || ''))) return res.status(400).json({ error: 'Pedido incompleto' })

  const url = env('VITE_SUPABASE_URL')
  const headers = { apikey: env('VITE_SUPABASE_ANON_KEY'), Authorization: `Bearer ${token}`, 'Accept-Profile': 'public' }
  const pedir = async (ruta) => {
    const r = await fetch(url + ruta, { headers })
    return r.ok ? r.json() : null
  }

  const yo = await pedir('/auth/v1/user')
  if (yo?.email?.toLowerCase() !== MARCELO.email) return res.status(403).json({ error: 'Solo avisa los viajes de Marcelo Maeso' })
  const [viaje] = (await pedir(`/rest/v1/flete_viajes?id=eq.${id}&select=*`)) || []
  if (!viaje || viaje.registrado_por !== MARCELO.usuario) return res.status(404).json({ error: 'Viaje no encontrado' })
  if (!(Date.now() - new Date(viaje.created_at).getTime() < RECIENTE_MS)) return res.status(409).json({ error: 'El viaje no es nuevo' })
  const lugares = (await pedir('/rest/v1/flete_lugares?select=id,nombre')) || []

  try {
    await enviar(armarAviso(viaje, lugares))
    console.log('[aviso-viaje] enviado', id)
    return res.status(200).json({ ok: true })
  } catch (err) {
    console.error('[aviso-viaje] no se pudo enviar', id, err.message)
    return res.status(502).json({ error: 'No se pudo enviar el correo' })
  }
}
