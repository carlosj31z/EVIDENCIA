// Configuración de Supabase (Project Settings → API).
// La anon key es pública por diseño; el acceso lo controlan las políticas RLS de supabase/setup.sql.
// Si se dejan vacíos, la app funciona en "modo local" (sin guardar nada).
window.APP_CONFIG = {
  SUPABASE_URL: "https://govkmqahpvnlmllboqsh.supabase.co",
  SUPABASE_ANON_KEY: "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImdvdmttcWFocHZubG1sbGJvcXNoIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODU1NTQzMDQsImV4cCI6MjEwMTEzMDMwNH0.eQF54dInVtjsIVZvWQuKmroy9eOmPbGo3pq_qGJJEJE",
  BUCKET: "evidencias"
};
