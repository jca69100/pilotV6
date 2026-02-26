-- Script SQL pour créer le bucket de stockage des fichiers logisticiens

-- 1. Créer le bucket pour les fichiers logisticiens
INSERT INTO storage.buckets (id, name, public)
VALUES ('logisticiens-files', 'logisticiens-files', false)
ON CONFLICT (id) DO NOTHING;

-- 2. Créer une policy pour permettre l'upload (authenticated + anon)
CREATE POLICY "Allow uploads for all users"
ON storage.objects FOR INSERT
TO public
WITH CHECK (bucket_id = 'logisticiens-files');

-- 3. Créer une policy pour permettre le téléchargement
CREATE POLICY "Allow downloads for all users"
ON storage.objects FOR SELECT
TO public
USING (bucket_id = 'logisticiens-files');

-- 4. Créer une policy pour permettre la suppression
CREATE POLICY "Allow deletes for all users"
ON storage.objects FOR DELETE
TO public
USING (bucket_id = 'logisticiens-files');

-- 5. Créer une table de métadonnées pour les fichiers logisticiens
CREATE TABLE IF NOT EXISTS logisticiens_metadata (
    id BIGSERIAL PRIMARY KEY,
    period_key TEXT NOT NULL UNIQUE,
    filename TEXT NOT NULL,
    storage_path TEXT NOT NULL,
    file_size INTEGER,
    year INTEGER NOT NULL,
    month INTEGER NOT NULL,
    uploaded_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- Index pour recherche rapide
CREATE INDEX IF NOT EXISTS idx_logisticiens_period ON logisticiens_metadata(period_key);
CREATE INDEX IF NOT EXISTS idx_logisticiens_year_month ON logisticiens_metadata(year, month);

-- Commentaire
COMMENT ON TABLE logisticiens_metadata IS 'Métadonnées des fichiers logisticiens stockés dans Supabase Storage';
