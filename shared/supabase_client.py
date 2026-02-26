"""
Client Supabase pour GreenLog
Version 1.0 - Février 2026
"""

import os
import streamlit as st
from supabase import create_client, Client
from typing import Optional

# Variable globale pour le client
_supabase_client: Optional[Client] = None

def init_supabase() -> Optional[Client]:
    """
    Initialise la connexion Supabase
    
    Returns:
        Client Supabase ou None si erreur
    """
    global _supabase_client
    
    # Si déjà initialisé, retourner le client existant
    if _supabase_client is not None:
        return _supabase_client
    
    try:
        # Récupérer les credentials depuis les secrets Streamlit
        supabase_url = st.secrets.get("SUPABASE_URL", os.getenv("SUPABASE_URL"))
        supabase_key = st.secrets.get("SUPABASE_KEY", os.getenv("SUPABASE_KEY"))
        
        if not supabase_url or not supabase_key:
            st.error("⚠️ Credentials Supabase manquants. Configurez SUPABASE_URL et SUPABASE_KEY dans .streamlit/secrets.toml")
            return None
        
        # Créer le client
        _supabase_client = create_client(supabase_url, supabase_key)
        
        return _supabase_client
        
    except Exception as e:
        st.error(f"❌ Erreur connexion Supabase : {str(e)}")
        return None

def get_supabase_client() -> Optional[Client]:
    """
    Retourne le client Supabase (initialise si nécessaire)
    
    Returns:
        Client Supabase ou None si erreur
    """
    if _supabase_client is None:
        return init_supabase()
    return _supabase_client

def test_connection() -> bool:
    """
    Teste la connexion à Supabase
    
    Returns:
        True si connexion OK, False sinon
    """
    try:
        client = get_supabase_client()
        if client is None:
            return False
        
        # Tester avec une requête simple
        response = client.table('colis_attendus').select("count").limit(1).execute()
        return True
        
    except Exception as e:
        print(f"Erreur test connexion : {str(e)}")
        return False

def reset_connection():
    """Réinitialise la connexion Supabase"""
    global _supabase_client
    _supabase_client = None
