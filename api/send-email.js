import { quienLlama, correoDeUsuario, limpio, limpiarLineas, enviar } from '../lib/correo.js'

const ROLES = ['admin', 'admin-palacio', 'receptor_reposiciones']

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' })
  }

  const llama = await quienLlama(req)
  if (!llama) return res.status(401).json({ error: 'Iniciá sesión' })
  if (!ROLES.includes(llama.yo.role)) return res.status(403).json({ error: 'Sin permiso' })

  const to = correoDeUsuario(llama.usuarios, req.body?.to)
  const displayName = limpio(req.body?.displayName)
  const delId = limpio(req.body?.delId, 20)
  const lines = limpiarLineas(req.body?.lines)

  if (!to || !lines.length) {
    return res.status(400).json({ error: 'Faltan datos' })
  }

  try {
    const linesList = lines
      .map(l => `• ${l.name} – Talle ${l.talle} (x${l.qty})`)
      .join('\n')

    const html = `
      <div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto">
        <div style="background:#121212;padding:24px;text-align:center">
          <div style="color:#FFD200;font-weight:bold;font-size:18px;letter-spacing:1px">INDUMENTARIA PEÑAROL</div>
        </div>
        <div style="padding:28px 24px;background:#fff;border:1px solid #e0e0e0">
          <p style="margin:0 0 12px;font-size:15px">Hola <strong>${displayName}</strong>,</p>
          <p style="margin:0 0 18px;font-size:15px">
            Tenés una entrega de indumentaria pendiente de confirmación:
          </p>
          <div style="background:#f8f8f8;border:1px solid #e0e0e0;border-radius:8px;padding:16px;margin-bottom:20px">
            <div style="font-weight:bold;font-size:12px;color:#888;letter-spacing:.05em;margin-bottom:10px">DETALLE DE ENTREGA #${delId}</div>
            ${lines.map(l => `
              <div style="display:flex;justify-content:space-between;padding:6px 0;border-bottom:1px solid #eee;font-size:14px">
                <span>${l.name} – Talle ${l.talle}</span>
                <span style="font-weight:bold">x${l.qty}</span>
              </div>`).join('')}
          </div>
          <a href="https://indumentaria-cap.vercel.app" style="display:inline-block;background:#FFD200;color:#121212;font-weight:bold;padding:12px 28px;border-radius:6px;text-decoration:none;font-size:14px">
            Aceptar o rechazar entrega
          </a>
          <div style="margin-top:20px;padding:12px 16px;background:#f0f4ff;border:1px solid #c7d4f0;border-radius:8px;font-size:13px;color:#444">
            <strong>Para ingresar al sistema usá:</strong><br/>
            Usuario: <span style="font-family:monospace;color:#1a1a1a">${to}</span><br/>
            Contraseña: la que elegiste al registrarte
          </div>
        </div>
        <div style="padding:16px 24px;background:#f0f0f0;font-size:12px;color:#888;text-align:center">
          ENTREGAS INDUMENTARIA PEÑAROL
        </div>
      </div>
    `

    await enviar({
      to,
      subject: `Entrega #${delId} pendiente de confirmación – Depósito Peñarol`,
      text: `Hola ${displayName},\n\nTenés una entrega de indumentaria pendiente de confirmación.\n\nDetalle:\n${linesList}\n\nIngresá a https://indumentaria-cap.vercel.app para aceptar o rechazar la entrega.\n\nDepósito Peñarol`,
      html,
    })

    res.status(200).json({ ok: true })

  } catch (err) {
    console.error('Error enviando email:', err.message)
    res.status(500).json({ error: 'No se pudo enviar el mail' })
  }
}
