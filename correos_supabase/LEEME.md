# Correos de registro y contraseña (Supabase)

Se configuran en Supabase > Authentication. Sin esto no llegan los mails.

1. **URL Configuration**: Site URL `https://indumentaria-cap.vercel.app` (sin barra final). En Redirect URLs agregar `https://indumentaria-cap.vercel.app/**`.
2. **Emails > SMTP Settings**: activar. Servidor `smtp.office365.com`, puerto `587`, remitente `Indumentaria Peñarol`. El usuario, la contraseña y el correo del remitente son los mismos que usa la app en Vercel (`SMTP_USER`, `SMTP_PASS`).
3. **Emails > Templates**:
   - Confirm signup, asunto `Confirmá tu cuenta de Indumentaria Peñarol`: pegar `confirmar_cuenta.html`.
   - Reset password, asunto `Cambiar tu contraseña de Indumentaria Peñarol`: pegar `recuperar_contraseña.html`.
