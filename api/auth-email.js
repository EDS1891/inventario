import { createHmac, timingSafeEqual } from 'node:crypto'
import { waitUntil } from '@vercel/functions'
import { enviar } from '../lib/correo.js'

// Lo llama Supabase (Authentication > Hooks > Send Email) para los mails de registro y contraseña.
// Supabase espera 5 segundos y Outlook tarda más de 10: se responde enseguida y se envía después.
const APP = 'https://indumentaria-cap.vercel.app'
const MAILS = {
  signup: {
    tipo: 'email', asunto: 'Confirmá tu cuenta de Indumentaria Peñarol', boton: 'Confirmar mi correo',
    texto: 'Creaste una cuenta en Indumentaria Peñarol. Falta confirmar que este correo es tuyo.',
    pie: 'Si no creaste esta cuenta, ignorá este mensaje.',
  },
  recovery: {
    tipo: 'recovery', asunto: 'Cambiar tu contraseña de Indumentaria Peñarol', boton: 'Elegir contraseña nueva',
    texto: 'Pediste cambiar tu contraseña de Indumentaria Peñarol.',
    pie: 'Si no lo pediste, ignorá este mensaje: tu contraseña no cambia.',
  },
}

const responder = (status, error) => Response.json(error ? { error: { http_code: status, message: error } } : {}, { status })

// Firma de Supabase: demuestra que el pedido es suyo y no de otra persona
function firmaValida(headers, cuerpo) {
  const secreto = (process.env.AUTH_HOOK_SECRET || '').trim().replace(/^v1,/, '').replace(/^whsec_/, '')
  const id = headers.get('webhook-id'), momento = headers.get('webhook-timestamp')
  if (!secreto || !id || !momento) return false
  if (!(Math.abs(Date.now() / 1000 - Number(momento)) < 300)) return false
  const esperada = createHmac('sha256', Buffer.from(secreto, 'base64')).update(`${id}.${momento}.${cuerpo}`).digest()
  return (headers.get('webhook-signature') || '').split(' ').some(f => {
    const [version, valor] = f.split(',')
    const recibida = Buffer.from(valor || '', 'base64')
    return version === 'v1' && recibida.length === esperada.length && timingSafeEqual(recibida, esperada)
  })
}

async function mandar(to, mail, tokenHash) {
  const enlace = `${APP}/?token_hash=${encodeURIComponent(tokenHash)}&type=${mail.tipo}`
  const mensaje = {
    to,
    subject: mail.asunto,
    text: `${mail.texto}\n\n${mail.boton}: ${enlace}\n\n${mail.pie}`,
    html: `<div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto">
  <div style="background:#121212;padding:24px;text-align:center;color:#FFD200;font-weight:bold;font-size:18px;letter-spacing:1px">INDUMENTARIA PEÑAROL</div>
  <div style="padding:28px 24px;background:#fff;border:1px solid #e0e0e0">
    <p style="margin:0 0 20px;font-size:15px">${mail.texto}</p>
    <a href="${enlace.replace(/&/g, '&amp;')}" style="display:inline-block;background:#FFD200;color:#121212;font-weight:bold;padding:12px 28px;border-radius:6px;text-decoration:none;font-size:14px">${mail.boton}</a>
    <p style="margin:20px 0 0;font-size:13px;color:#777">${mail.pie}</p>
  </div>
</div>`,
  }
  try {
    await enviar(mensaje)
    console.log('[auth-email] enviado:', mail.tipo)
  } catch (err) {
    console.error('[auth-email] no se pudo enviar:', mail.tipo, err.message)
  }
}

export async function POST(request) {
  const cuerpo = await request.text()
  if (!firmaValida(request.headers, cuerpo)) return responder(401, 'Firma inválida')
  const { user, email_data: datos } = JSON.parse(cuerpo)
  const mail = Object.hasOwn(MAILS, datos?.email_action_type) ? MAILS[datos.email_action_type] : null
  if (!mail || !user?.email || !datos.token_hash) return responder(400, 'Tipo de mail no configurado')
  waitUntil(mandar(user.email, mail, datos.token_hash))
  return responder(200)
}
