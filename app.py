import re
from io import BytesIO
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

st.set_page_config(page_title='Comparaison Clients', page_icon='📊', layout='wide')

def norm_name(s):
    if pd.isna(s):
        return ''
    return re.sub(r'\s+', ' ', str(s).replace('\xa0', ' ')).strip().upper()

def to_num(x):
    if pd.isna(x):
        return 0.0
    try:
        return float(str(x).replace('\xa0', '').replace(' ', '').replace(',', '.'))
    except ValueError:
        return 0.0

def read_tableau_de_bord(path):
    with pd.ExcelFile(path) as xl:
        names = sorted(xl.sheet_names, key=lambda n: 0 if 'tableau' in n.lower() else 1)
        for sh in names:
            raw = xl.parse(sh, header=None)
            for i in range(min(40, len(raw))):
                row = [norm_name(v) for v in raw.iloc[i].tolist()]
                if 'NOM_CLIENT' in row:
                    cumul = next((j for j,v in enumerate(row) if v.startswith('CUMUL')), None)
                    if cumul is not None:
                        data = raw.iloc[i+1:, [row.index('NOM_CLIENT'), cumul]].copy()
                        data.columns = ['Client', 'Cumul_TDB']
                        return data
    raise ValueError("Colonnes Nom_Client et CUMUL introuvables.")

def read_situation(path, sheet):
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    for i in range(min(40, len(raw))):
        row = [norm_name(v) for v in raw.iloc[i].tolist()]
        cumul = next((j for j,v in enumerate(row) if v.startswith('CUMUL')), None)
        if cumul is not None:
            data = raw.iloc[i+1:, [1, cumul]].copy()
            data.columns = ['Client', 'Cumul_SIT']
            return data
    raise ValueError(f'Colonne CUMUL introuvable dans {sheet}.')

def clean(df, value_col):
    df = df.copy()
    df['Client'] = df['Client'].map(norm_name)
    df[value_col] = df[value_col].map(to_num)
    return df[df['Client'] != ''].groupby('Client', as_index=False)[value_col].sum()

def compare(f1, f2, sheet):
    t1 = clean(read_tableau_de_bord(BytesIO(f1)), 'Cumul_TDB')
    t2 = clean(read_situation(BytesIO(f2), sheet), 'Cumul_SIT')
    res = t1.merge(t2, on='Client', how='outer', indicator=True)
    res[['Cumul_TDB','Cumul_SIT']] = res[['Cumul_TDB','Cumul_SIT']].fillna(0.0)
    res['Différence'] = (res['Cumul_TDB'] - res['Cumul_SIT']).round(2)
    res['Statut'] = 'OK'
    res.loc[res['Différence'].abs() >= 0.01, 'Statut'] = 'Différence'
    res.loc[res['_merge'] == 'left_only', 'Statut'] = 'Absent de la Situation'
    res.loc[res['_merge'] == 'right_only', 'Statut'] = 'Absent du Tableau de bord'
    order = {'Différence':0,'Absent de la Situation':1,'Absent du Tableau de bord':2,'OK':3}
    res['_order'] = res['Statut'].map(order)
    res = res.sort_values(['_order','Client']).drop(columns=['_order','_merge']).reset_index(drop=True)
    return res.rename(columns={'Cumul_TDB':'Cumul Tableau de bord','Cumul_SIT':f'Cumul Situation ({sheet})'})

def export_excel(res):
    output = BytesIO()
    res.to_excel(output, index=False, sheet_name='Comparaison', engine='openpyxl')
    output.seek(0)
    wb = load_workbook(output)
    ws = wb['Comparaison']
    colors = {'Différence':'F8CBAD','OK':'C6E0B4'}
    for c in ws[1]:
        c.font = Font(bold=True)
    for row in ws.iter_rows(min_row=2):
        fill = PatternFill('solid', fgColor=colors.get(row[4].value,'FFE699'))
        for c in row:
            c.fill = fill
        for c in row[1:4]:
            c.number_format = '#,##0.00'
    for col,w in zip('ABCDE',(35,22,28,16,28)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    result = BytesIO()
    wb.save(result)
    return result.getvalue()

st.title('📊 Comparaison Clients')
st.caption('Rapprochement automatique des soldes clients')
c1,c2 = st.columns(2)
with c1:
    f1 = st.file_uploader('01. Tableau de bord', type=['xlsx','xlsm','xls'], key='tdb')
with c2:
    f2 = st.file_uploader('02. Situation clients', type=['xlsx','xlsm','xls'], key='sit')
sheet = None
if f2 is not None:
    try:
        with pd.ExcelFile(BytesIO(f2.getvalue())) as xl:
            names = xl.sheet_names
        sheet = st.selectbox('Choisir la journée (feuille Excel)', names, index=len(names)-1)
    except Exception as e:
        st.error(f'Impossible de lire le fichier Situation : {e}')
import hashlib
signature = (hashlib.sha256(f1.getvalue()).hexdigest(), hashlib.sha256(f2.getvalue()).hexdigest(), sheet) if f1 is not None and f2 is not None and sheet is not None else None
if st.session_state.get('signature') != signature:
    st.session_state.pop('result', None)
if st.button('Lancer la comparaison', type='primary', use_container_width=True, disabled=signature is None):
    st.session_state.pop('result', None)
    try:
        with st.spinner('Comparaison en cours...'):
            res = compare(f1.getvalue(), f2.getvalue(), sheet)
            st.session_state['result'] = res
            st.session_state['signature'] = signature
    except Exception as e:
        st.error(f'Erreur : {e}')
if 'result' in st.session_state:
    res = st.session_state['result']
    ok = int((res['Statut'] == 'OK').sum())
    st.success('Comparaison terminée.')
    a,b,c = st.columns(3)
    a.metric('Clients comparés', len(res))
    b.metric('Clients conformes', ok)
    c.metric('Anomalies', len(res)-ok)
    only = st.checkbox('Afficher uniquement les anomalies')
    view = res[res['Statut'] != 'OK'] if only else res
    st.dataframe(view, hide_index=True, use_container_width=True)
    st.download_button('Télécharger le rapport Excel', data=export_excel(res), file_name='Comparaison_Clients.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
else:
    st.info('Sélectionnez les deux fichiers Excel pour commencer.')
