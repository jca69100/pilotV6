-- Table pour sauvegarder TOUTES les analyses de manière permanente
-- Cette table garantit qu'aucune analyse ne sera perdue

CREATE TABLE IF NOT EXISTS analyses_sauvegardees (
    id BIGSERIAL PRIMARY KEY,
    
    -- Identification
    module_name TEXT NOT NULL,  -- 'dhl', 'chronopost', 'colissimo', 'dpd', 'mondial_relay', 'colis_prive'
    
    -- Données complètes de l'analyse (JSONB pour flexibilité)
    data JSONB NOT NULL,
    
    -- Métadonnées
    nb_lignes INTEGER DEFAULT 0,
    periode TEXT,  -- Ex: "2026-02" pour Février 2026
    description TEXT,
    
    -- Audit
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- Index pour recherche rapide
CREATE INDEX IF NOT EXISTS idx_analyses_module ON analyses_sauvegardees(module_name);
CREATE INDEX IF NOT EXISTS idx_analyses_periode ON analyses_sauvegardees(periode);
CREATE INDEX IF NOT EXISTS idx_analyses_created ON analyses_sauvegardees(created_at DESC);

-- Trigger pour mettre à jour updated_at automatiquement
CREATE OR REPLACE FUNCTION update_analyses_updated_at()
RETURNS TRIGGER AS $$
BEGIN
    NEW.updated_at = NOW();
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER trigger_analyses_updated_at
    BEFORE UPDATE ON analyses_sauvegardees
    FOR EACH ROW
    EXECUTE FUNCTION update_analyses_updated_at();

-- Commentaire
COMMENT ON TABLE analyses_sauvegardees IS 'Sauvegarde permanente de toutes les analyses transporteurs - ZÉRO perte de données';

-- Vue pour voir les dernières analyses par module
CREATE OR REPLACE VIEW v_dernieres_analyses AS
SELECT DISTINCT ON (module_name)
    id,
    module_name,
    nb_lignes,
    periode,
    description,
    created_at,
    updated_at
FROM analyses_sauvegardees
ORDER BY module_name, created_at DESC;

COMMENT ON VIEW v_dernieres_analyses IS 'Vue des analyses les plus récentes par module';
