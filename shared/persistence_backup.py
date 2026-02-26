"""
Système de persistance Supabase
Version avec st.session_state pour fichiers logisticiens
"""

import pandas as pd
import json
from datetime import datetime
from typing import Optional, Dict, List, Any
import streamlit as st

try:
    from shared.supabase_client import get_supabase_client
except:
    from supabase_client import get_supabase_client

TABLE_MAPPING = {
    'attendus': 'colis_attendus',
    'attendus_csv': 'colis_attendus',
    'attendus_manual': 'colis_attendus',
    'indemnisations': 'indemnisations',
    'erreurs_expedition': 'erreurs_expedition',
}

def save_module_data(module_name: str, data: Any) -> bool:
    try:
        client = get_supabase_client()
        if not client:
            return False
        
        if isinstance(data, dict) and 'df' in data:
            df = data['df']
        elif isinstance(data, pd.DataFrame):
            df = data
        elif isinstance(data, dict):
            return _save_special_data(module_name, data)
        else:
            return False
        
        table_name = TABLE_MAPPING.get(module_name, module_name)
        
        if df.empty:
            client.table(table_name).delete().neq('id', 0).execute()
            return True
        
        records = prepare_records_for_save(df, module_name, table_name)
        if not records:
            return True
        
        client.table(table_name).delete().neq('id', 0).execute()
        client.table(table_name).insert(records).execute()
        return True
    except Exception as e:
        print(f"Erreur: {e}")
        return False

def load_module_data(module_name: str) -> Any:
    try:
        client = get_supabase_client()
        if not client:
            return None
        
        if 'custom' in module_name or 'clients' in module_name:
            return _load_special_data(module_name)
        
        table_name = TABLE_MAPPING.get(module_name, module_name)
        response = client.table(table_name).select('*').execute()
        
        if not response.data:
            return {'df': pd.DataFrame()}
        
        df = pd.DataFrame(response.data)
        df = adapt_columns_from_supabase(df, module_name, table_name)
        cols_to_drop = ['id', 'created_at']
        df = df.drop(columns=[col for col in cols_to_drop if col in df.columns])
        
        return {'df': df}
    except Exception as e:
        print(f"Erreur: {e}")
        return None

def _save_special_data(module_name: str, data: Dict) -> bool:
    try:
        client = get_supabase_client()
        if not client:
            return False
        if 'clients' in data:
            clients_list = data['clients']
            client.table('custom_partenaires').delete().neq('id', 0).execute()
            if clients_list:
                records = [{'nom': nom} for nom in clients_list]
                client.table('custom_partenaires').insert(records).execute()
            return True
        return False
    except:
        return False

def _load_special_data(module_name: str) -> Dict:
    try:
        client = get_supabase_client()
        if not client:
            return {'clients': []}
        response = client.table('custom_partenaires').select('nom').execute()
        if not response.data:
            return {'clients': []}
        clients = [record['nom'] for record in response.data]
        return {'clients': sorted(clients)}
    except:
        return {'clients': []}

def prepare_records_for_save(df: pd.DataFrame, module_name: str, table_name: str) -> List[Dict]:
    records = df.to_dict('records')
    for record in records:
        for key in list(record.keys()):
            if pd.isna(record[key]):
                record[key] = None
    if table_name == 'colis_attendus':
        return map_attendus_to_supabase(records)
    elif table_name == 'indemnisations':
        return map_indemnisations_to_supabase(records)
    elif table_name == 'erreurs_expedition':
        return map_erreurs_to_supabase(records)
    return records

def adapt_columns_from_supabase(df: pd.DataFrame, module_name: str, table_name: str) -> pd.DataFrame:
    if table_name == 'colis_attendus':
        return map_attendus_from_supabase(df)
    elif table_name == 'indemnisations':
        return map_indemnisations_from_supabase(df)
    elif table_name == 'erreurs_expedition':
        return map_erreurs_from_supabase(df)
    return df

def map_attendus_to_supabase(records: List[Dict]) -> List[Dict]:
    mapped = []
    for record in records:
        mapped.append({
            'date': record.get('Date') or record.get('date'),
            'partenaire': record.get('Partenaire') or record.get('partenaire'),
            'transporteur': record.get('Transporteur') or record.get('transporteur'),
            'nb_colis': int(record.get('Nb_Colis') or record.get('nb_colis') or 1),
            'commentaire': record.get('Notes') or record.get('commentaire') or '',
            'timestamp': record.get('Timestamp') or record.get('timestamp') or datetime.now().isoformat(),
        })
    return mapped

def map_attendus_from_supabase(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        'date': 'Date', 'partenaire': 'Partenaire', 'transporteur': 'Transporteur',
        'nb_colis': 'Nb_Colis', 'commentaire': 'Notes', 'timestamp': 'Timestamp',
    }
    for old, new in rename_map.items():
        if old in df.columns:
            df = df.rename(columns={old: new})
    return df

def map_indemnisations_to_supabase(records: List[Dict]) -> List[Dict]:
    mapped = []
    for record in records:
        mapped.append({
            'date_demande': record.get('Date') or record.get('date_demande'),
            'date_remboursement': record.get('Date_Remboursement') or record.get('date_remboursement'),
            'num_reclamation': record.get('Num_Commande') or record.get('num_reclamation'),
            'transporteur': record.get('Transporteur') or record.get('transporteur'),
            'statut': record.get('Statut') or record.get('statut'),
            'montant_demande': float(record.get('Montant_A_Charge') or record.get('montant_demande') or 0),
            'montant_obtenu': float(record.get('Montant_Indemnise') or record.get('montant_obtenu') or 0),
            'notes': record.get('Notes') or record.get('notes') or '',
            'timestamp': record.get('Timestamp') or record.get('timestamp') or datetime.now().isoformat(),
        })
    return mapped

def map_indemnisations_from_supabase(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        'date_demande': 'Date', 'date_remboursement': 'Date_Remboursement',
        'num_reclamation': 'Num_Commande', 'transporteur': 'Transporteur',
        'statut': 'Statut', 'montant_demande': 'Montant_A_Charge',
        'montant_obtenu': 'Montant_Indemnise', 'notes': 'Notes', 'timestamp': 'Timestamp',
    }
    for old, new in rename_map.items():
        if old in df.columns:
            df = df.rename(columns={old: new})
    if 'taux_obtention' in df.columns:
        df = df.drop(columns=['taux_obtention'])
    return df

def map_erreurs_to_supabase(records: List[Dict]) -> List[Dict]:
    mapped = []
    for record in records:
        mapped.append({
            'date': record.get('Date') or record.get('date'),
            'partenaire': record.get('Partenaire') or record.get('partenaire'),
            'num_commande': record.get('Num_Commande') or record.get('num_commande'),
            'transporteur': record.get('Transporteur') or record.get('transporteur'),
            'picking': record.get('Picking') or record.get('picking') or '',
            'packing': record.get('Packing') or record.get('packing') or '',
            'transport': record.get('Transport') or record.get('transport') or '',
            'montant_a_charge': float(record.get('Montant_A_Charge') or record.get('montant_a_charge') or 0),
            'notes': record.get('Notes') or record.get('notes') or '',
            'timestamp': record.get('Timestamp') or record.get('timestamp') or datetime.now().isoformat(),
        })
    return mapped

def map_erreurs_from_supabase(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        'date': 'Date', 'partenaire': 'Partenaire', 'num_commande': 'Num_Commande',
        'transporteur': 'Transporteur', 'picking': 'Picking', 'packing': 'Packing',
        'transport': 'Transport', 'montant_a_charge': 'Montant_A_Charge',
        'notes': 'Notes', 'timestamp': 'Timestamp',
    }
    for old, new in rename_map.items():
        if old in df.columns:
            df = df.rename(columns={old: new})
    return df

def load_custom_partenaires() -> List[str]:
    data = _load_special_data('custom_partenaires')
    return data.get('clients', [])

def save_custom_partenaires(partenaires_list: List[str]) -> bool:
    return _save_special_data('custom_partenaires', {'clients': partenaires_list})

def add_custom_partenaire(partenaire_name: str) -> bool:
    current = load_custom_partenaires()
    if partenaire_name not in current:
        current.append(partenaire_name)
        return save_custom_partenaires(sorted(current))
    return True

def save_to_library(data_dict: Dict) -> bool:
    try:
        client = get_supabase_client()
        if not client:
            return False
        df = data_dict.get('df')
        if df is None or df.empty:
            return True
        data_json = df.to_json(orient='records', date_format='iso')
        record = {
            'module_name': data_dict.get('module_name', 'unknown'),
            'data': json.loads(data_json),
            'description': data_dict.get('description', ''),
            'timestamp': datetime.now().isoformat()
        }
        client.table('library_archives').insert(record).execute()
        return True
    except:
        return False

# FICHIERS LOGISTICIENS - SESSION STATE
def load_logisticiens_library() -> Dict:
    """Charge depuis st.session_state - persiste pendant la session"""
    if 'logisticiens_library' not in st.session_state:
        st.session_state['logisticiens_library'] = {}
    return st.session_state['logisticiens_library']

def save_logisticiens_library(library: Dict) -> bool:
    """Sauvegarde dans st.session_state"""
    st.session_state['logisticiens_library'] = library
    if library:
        files_count = len(library)
        st.success(f"✅ {files_count} fichier(s) logisticien(s) sauvegardé(s) pour cette session")
    return True

def load_library() -> Dict:
    try:
        client = get_supabase_client()
        if not client:
            return {}
        response = client.table('library_archives').select('*').order('timestamp', desc=True).execute()
        if not response.data:
            return {}
        library = {}
        for record in response.data:
            module_name = record.get('module_name', 'unknown')
            timestamp = record.get('timestamp', datetime.now().isoformat())
            try:
                dt = datetime.fromisoformat(timestamp.replace('Z', '+00:00'))
                period_key = f"{dt.year}_{dt.month:02d}"
            except:
                period_key = "unknown"
            if period_key not in library:
                library[period_key] = {}
            if module_name not in library[period_key]:
                library[period_key][module_name] = []
            library[period_key][module_name].append({
                'id': record['id'],
                'description': record.get('description', ''),
                'timestamp': timestamp
            })
        return library
    except:
        return {}

def save_library(library: Dict) -> bool:
    return True

def init_save_dir():
    pass

def delete_module_data(module_name: str) -> bool:
    try:
        client = get_supabase_client()
        if not client:
            return False
        table_name = TABLE_MAPPING.get(module_name, module_name)
        client.table(table_name).delete().neq('id', 0).execute()
        return True
    except:
        return False

save_module_files = lambda *args, **kwargs: True
load_module_files = lambda *args, **kwargs: None
save_shared_logisticiens = lambda *args, **kwargs: True
load_shared_logisticiens = lambda *args, **kwargs: {}
