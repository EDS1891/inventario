# Correos de registro y contraseña (Supabase)

Se configuran en Supabase > Authentication. Sin esto no llegan los mails.

1. **URL Configuration**: Site URL `https://indumentaria-cap.vercel.app` (sin barra final). En Redirect URLs agregar `https://indumentaria-cap.vercel.app/**`.
2. **Emails > SMTP Settings**: activar. Servidor `smtp.office365.com`, puerto `587`, remitente `Indumentaria Peñarol`. El usuario, la contraseña y el correo del remitente son los mismos que usa la app en Vercel (`SMTP_USER`, `SMTP_PASS`).
3. **Emails > Templates**:
   - Confirm signup, asunto `Confirmá tu cuenta de Indumentaria Peñarol`: pegar `confirmar_cuenta.html`.
   - Reset password, asunto `Cambiar tu contraseña de Indumentaria Peñarol`: pegar `recuperar_contraseña.html`.

## Envío desde la app (reemplaza al SMTP de Supabase)

Supabase corta a los 10 segundos y Outlook tarda más, por eso los mails los manda `api/auth-email.js`.

1. Supabase > Authentication > Hooks > Send Email hook: tipo HTTPS, dirección `https://indumentaria-cap.vercel.app/api/auth-email`. Generar la clave.
2. Vercel > proyecto > Settings > Environment Variables: `AUTH_HOOK_SECRET` con esa clave (Production). Volver a desplegar.
3. Recién entonces activar el hook. Los textos salen del código, no de las plantillas de Supabase.

Para volver atrás: desactivar el hook; Supabase vuelve a usar el SMTP.
