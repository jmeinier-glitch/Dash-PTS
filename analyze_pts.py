#!/usr/bin/env python3
"""
Script Python - Dashboard PTS (Analyse de Stock & Fiabilité)
Utilisant pandas et matplotlib conformément aux exigences logistiques.
"""

import pandas as pd
import matplotlib.pyplot as plt
import sys
import os

def analyze_stock_pts(file_path):
    print(f"--- Analyse du fichier PTS : {file_path} ---")
    
    # 1. Chargement des données
    df = pd.read_excel(file_path)
    total_initial = len(df)
    
    # Normalisation des colonnes (minuscules, sans espaces)
    df.columns = [c.strip().lower() for c in df.columns]
    
    # Détection automatique des colonnes
    loc_col = next((c for c in df.columns if 'location' in c or 'emplacement' in c), 'location')
    pal_col = next((c for c in df.columns if 'palette' in c or 'lpn' in c or 'container' in c), 'palette')
    grp_col = next((c for c in df.columns if 'wms_pts_group_id' in c or 'group' in c), 'wms_pts_group_id')
    pts_col = next((c for c in df.columns if 'wms_pts_id' in c or 'pts_id' in c), 'wms_pts_id')
    type_col = next((c for c in df.columns if 'wms_pts_type' in c or 'type' in c), 'wms_pts_type')
    date_col = next((c for c in df.columns if 'creation_date' in c or 'date' in c), 'creation_date')
    
    # Nettoyage 1 : ignorer les lignes où location est vide
    df_clean = df[df[loc_col].notna() & (df[loc_col].astype(str).str.strip() != '')].copy()
    
    # Regroupement par palette
    palettes = df_clean.groupby(pal_col)
    
    valid_palettes = []
    excluded_palettes = []
    
    for pal_id, group in palettes:
        # Exclure si wms_pts_group_id ou wms_pts_id est vide ou ne contient que des espaces
        has_empty_pts = False
        for _, row in group.iterrows():
            g_val = str(row.get(grp_col, '')).strip()
            p_val = str(row.get(pts_col, '')).strip()
            if g_val == '' or g_val.lower() == 'nan' or p_val == '' or p_val.lower() == 'nan':
                has_empty_pts = True
                break
                
        if has_empty_pts:
            excluded_palettes.append(pal_id)
        else:
            valid_palettes.append(group)
            
    # Calcul des KPI
    total_excluded = len(excluded_palettes)
    total_initial_palettes = len(palettes)
    pct_excluded = (total_excluded / total_initial_palettes * 100) if total_initial_palettes > 0 else 0
    
    analyzed_data = pd.concat(valid_palettes) if valid_palettes else pd.DataFrame(columns=df.columns)
    
    # Analyse Mono vs Multi PTS par palette
    palette_reliability = []
    for pal_id, group in valid_palettes:
        unique_groups = group[grp_col].nunique()
        is_mono = (unique_groups == 1)
        loc = str(group.iloc[0][loc_col])
        ptype = str(group.iloc[0].get(type_col, 'Standard'))
        cdate = str(group.iloc[0].get(date_col, ''))
        
        # Zone
        loc_upper = loc.upper()
        if loc_upper.startswith('A1'): zone = 'Zone A1'
        elif loc_upper.startswith('A2'): zone = 'Zone A2'
        elif loc_upper.startswith('D1'): zone = 'Zone D1'
        elif loc_upper.startswith('BK'): zone = 'Zone BK'
        elif 'COMP' in loc_upper: zone = 'Zone COMP'
        else: zone = 'Autres'
        
        # Préfixe
        pal_str = str(pal_id)
        prefix = '20' if pal_str.startswith('20') else ('33' if pal_str.startswith('33') else 'Autres')
        
        palette_reliability.append({
            'palette': pal_id,
            'is_mono': is_mono,
            'zone': zone,
            'type': ptype,
            'prefix': prefix,
            'creation_date': cdate
        })
        
    df_rel = pd.DataFrame(palette_reliability)
    total_analyzed = len(df_rel)
    mono_count = df_rel['is_mono'].sum() if total_analyzed > 0 else 0
    global_reliability = (mono_count / total_analyzed * 100) if total_analyzed > 0 else 0
    
    print(f"\n--- RÉSULTATS KPI PTS ---")
    print(f"KPI 1: Fiabilité Globale (Mono-PTS) : {global_reliability:.2f}% ({mono_count}/{total_analyzed})")
    print(f"KPI 2: % Palettes Exclues (Sans PTS) : {pct_excluded:.2f}% ({total_excluded}/{total_initial_palettes})")
    
    # Génération des graphiques avec Matplotlib
    if total_analyzed > 0:
        fig, axes = plt.subplots(1, 2, figsize=(12, 5))
        
        # Graphique 1: Répartition Mono vs Multi PTS
        mono_multi_counts = df_rel['is_mono'].value_counts()
        labels = ['Mono-PTS (Fiable)', 'Multi-PTS']
        values = [mono_multi_counts.get(True, 0), mono_multi_counts.get(False, 0)]
        axes[0].pie(values, labels=labels, colors=['#EC008C', '#8237FA'], autopct='%1.1f%%', startangle=90)
        axes[0].set_title('Répartition Mono / Multi PTS')
        
        # Graphique 2: Fiabilité par Zone
        zone_rel = df_rel.groupby('zone')['is_mono'].mean() * 100
        zone_rel.plot(kind='bar', ax=axes[1], color='#0014FA')
        axes[1].set_title('Fiabilité (%) par Zone')
        axes[1].set_ylabel('% Fiabilité')
        axes[1].set_ylim(0, 100)
        plt.xticks(rotation=45)
        
        plt.tight_layout()
        chart_path = 'dashboard_pts_charts.png'
        plt.savefig(chart_path)
        print(f"Graphiques sauvegardés sous : {chart_path}")
        
    # Génération du fichier Excel de sortie : Dashboard_Consolide.xlsx
    output_file = 'Dashboard_Consolide.xlsx'
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df_clean.to_excel(writer, sheet_name='Detail_Palettes', index=False)
        multi_pts_df = df_rel[df_rel['is_mono'] == False]
        multi_pts_df.to_excel(writer, sheet_name='Multi_PTS_Isoles', index=False)
        
    print(f"Fichier de sortie généré avec succès : {output_file}")

if __name__ == '__main__':
    # Exemple d'exécution si un fichier est passé en argument
    if len(sys.argv) > 1:
        analyze_stock_pts(sys.argv[1])
    else:
        print("Veuillez fournir un fichier Excel en argument (ex: python3 analyze_pts.py stock.xlsx)")
