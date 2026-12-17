import { createClient } from '@supabase/supabase-js'

const clean = s => (s || '').replace(/^﻿/, '').trim()

function fetchWithTimeout(url, options = {}) {
  const controller = new AbortController()
  // Registro y recuperación esperan a que Outlook acepte el mail, que tarda unos 25 segundos
  const mandaMail = /\/auth\/v1\/(signup|recover)/.test(String(url))
  const id = setTimeout(() => controller.abort(), mandaMail ? 60000 : 15000)
  return fetch(url, { ...options, signal: controller.signal }).finally(() => clearTimeout(id))
}

export const supabase = createClient(
  clean(import.meta.env.VITE_SUPABASE_URL),
  clean(import.meta.env.VITE_SUPABASE_ANON_KEY),
  { global: { fetch: fetchWithTimeout } }
)
