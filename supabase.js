import { createClient } from '@supabase/supabase-js'

const SUPABASE_URL = 'https://rvjybzkpljprmrugnxaf.supabase.co'
const SUPABASE_KEY = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InJ2anliemtwbGpwcm1ydWdueGFmIiwicm9sZSI6ImFub24iLCJpYXQiOjE3Nzg1MzExNDIsImV4cCI6MjA5NDEwNzE0Mn0.5PpzsgD1a0E2BywwDkQIMY1RGv80bXJZ9PzikPubWbE'

export const supabase = createClient(SUPABASE_URL, SUPABASE_KEY)

export const BOSTA_TEMPLATE_URL = 'https://rvjybzkpljprmrugnxaf.supabase.co/storage/v1/object/public/templates/bosta-reference%20sheet.xlsx'
