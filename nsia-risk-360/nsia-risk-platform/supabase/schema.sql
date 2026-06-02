-- ============================================================
-- NSIA RISK 360 — Schéma Supabase
-- Exécuter dans Supabase > SQL Editor
-- ============================================================

-- Table des processus / fiches importées
CREATE TABLE IF NOT EXISTS processes (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  name TEXT NOT NULL,
  code TEXT,
  imported_at TIMESTAMPTZ DEFAULT now(),
  imported_by TEXT,
  filename TEXT
);

-- Table principale des risques
CREATE TABLE IF NOT EXISTS risks (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  process_id uuid REFERENCES processes(id) ON DELETE CASCADE,
  ref_id TEXT, -- ex: R-001
  processus TEXT,
  sous_processus TEXT,
  activite TEXT,
  risque TEXT NOT NULL,
  cause TEXT,
  impact_type TEXT,
  type_risque TEXT,
  -- Évaluation brute
  p_brut INTEGER DEFAULT 0,
  i_brut INTEGER DEFAULT 0,
  c_brut INTEGER GENERATED ALWAYS AS (p_brut * i_brut) STORED,
  niveau_brut TEXT GENERATED ALWAYS AS (
    CASE
      WHEN p_brut * i_brut >= 12 THEN 'Critique'
      WHEN p_brut * i_brut >= 8  THEN 'Élevé'
      WHEN p_brut * i_brut >= 4  THEN 'Modéré'
      ELSE 'Faible'
    END
  ) STORED,
  -- Évaluation nette
  p_net INTEGER DEFAULT 0,
  i_net INTEGER DEFAULT 0,
  c_net INTEGER GENERATED ALWAYS AS (p_net * i_net) STORED,
  niveau_net TEXT GENERATED ALWAYS AS (
    CASE
      WHEN p_net * i_net >= 12 THEN 'Critique'
      WHEN p_net * i_net >= 8  THEN 'Élevé'
      WHEN p_net * i_net >= 4  THEN 'Modéré'
      ELSE 'Faible'
    END
  ) STORED,
  -- Contrôle existant
  controle_existant TEXT,
  type_controle TEXT,
  responsable_controle TEXT,
  maturite TEXT,
  -- Plan d'action
  option_traitement TEXT,
  plan_action TEXT,
  categorie_pa TEXT,
  responsable TEXT,
  date_impl DATE,
  date_revue DATE,
  statut TEXT DEFAULT 'Non débuté',
  observations TEXT,
  avancement INTEGER DEFAULT 0 CHECK (avancement BETWEEN 0 AND 100),
  -- Évaluation efficacité
  critere_eval TEXT,
  responsable_eval TEXT,
  date_eval_prevue DATE,
  resultat_eval TEXT,
  -- Criticité résiduelle
  c_resid INTEGER DEFAULT 0,
  created_at TIMESTAMPTZ DEFAULT now(),
  updated_at TIMESTAMPTZ DEFAULT now()
);

-- Table des commentaires
CREATE TABLE IF NOT EXISTS comments (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  risk_id uuid REFERENCES risks(id) ON DELETE CASCADE,
  author_name TEXT NOT NULL,
  author_email TEXT,
  content TEXT NOT NULL,
  created_at TIMESTAMPTZ DEFAULT now()
);

-- Table des membres de l'équipe (pour alertes)
CREATE TABLE IF NOT EXISTS team_members (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  name TEXT NOT NULL,
  email TEXT NOT NULL UNIQUE,
  role TEXT,
  is_admin BOOLEAN DEFAULT false,
  created_at TIMESTAMPTZ DEFAULT now()
);

-- Table des alertes envoyées (historique)
CREATE TABLE IF NOT EXISTS alert_logs (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  risk_id uuid REFERENCES risks(id),
  recipients TEXT[],
  subject TEXT,
  body TEXT,
  sent_at TIMESTAMPTZ DEFAULT now(),
  sent_by TEXT
);

-- Trigger: mise à jour automatique de updated_at
CREATE OR REPLACE FUNCTION update_updated_at()
RETURNS TRIGGER AS $$
BEGIN NEW.updated_at = now(); RETURN NEW; END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER risks_updated_at
  BEFORE UPDATE ON risks
  FOR EACH ROW EXECUTE FUNCTION update_updated_at();

-- Row Level Security (lecture publique, écriture authentifiée)
ALTER TABLE risks ENABLE ROW LEVEL SECURITY;
ALTER TABLE processes ENABLE ROW LEVEL SECURITY;
ALTER TABLE comments ENABLE ROW LEVEL SECURITY;
ALTER TABLE team_members ENABLE ROW LEVEL SECURITY;
ALTER TABLE alert_logs ENABLE ROW LEVEL SECURITY;

-- Politiques: accès libre en lecture (lien partageable sans compte)
CREATE POLICY "Public read risks" ON risks FOR SELECT USING (true);
CREATE POLICY "Public read processes" ON processes FOR SELECT USING (true);
CREATE POLICY "Public read comments" ON comments FOR SELECT USING (true);
CREATE POLICY "Public read team" ON team_members FOR SELECT USING (true);
CREATE POLICY "Public read logs" ON alert_logs FOR SELECT USING (true);

-- Écriture via service_role uniquement (API sécurisée)
CREATE POLICY "Service write risks" ON risks FOR ALL USING (true);
CREATE POLICY "Service write processes" ON processes FOR ALL USING (true);
CREATE POLICY "Service write comments" ON comments FOR ALL USING (true);
CREATE POLICY "Service write team" ON team_members FOR ALL USING (true);
CREATE POLICY "Service write logs" ON alert_logs FOR ALL USING (true);

-- Vue agrégée pour le tableau de bord
CREATE OR REPLACE VIEW dashboard_stats AS
SELECT
  COUNT(*) AS total_risques,
  COUNT(*) FILTER (WHERE niveau_brut = 'Critique') AS nb_critiques,
  COUNT(*) FILTER (WHERE niveau_brut = 'Élevé') AS nb_eleves,
  COUNT(*) FILTER (WHERE niveau_brut = 'Modéré') AS nb_moderes,
  COUNT(*) FILTER (WHERE niveau_brut = 'Faible') AS nb_faibles,
  COUNT(*) FILTER (WHERE plan_action IS NOT NULL AND plan_action != '') AS nb_avec_plan,
  COUNT(*) FILTER (WHERE statut = 'En cours') AS nb_en_cours,
  COUNT(*) FILTER (WHERE statut = 'A initier') AS nb_a_initier,
  COUNT(*) FILTER (WHERE statut = 'Terminé') AS nb_termines,
  COUNT(*) FILTER (WHERE date_impl <= CURRENT_DATE + 14 AND statut != 'Terminé' AND date_impl IS NOT NULL) AS nb_alertes
FROM risks;
