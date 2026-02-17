import streamlit as st
import pandas as pd
import datetime
import glob
import io

def get_festivita_italiane(anno):
    festivita = [
        datetime.date(anno, 1, 1), datetime.date(anno, 1, 6),
        datetime.date(anno, 4, 25), datetime.date(anno, 5, 1),
        datetime.date(anno, 6, 2), datetime.date(anno, 8, 15),
        datetime.date(anno, 11, 1), datetime.date(anno, 12, 8),
        datetime.date(anno, 12, 25), datetime.date(anno, 12, 26),
    ]
    a, b, c = anno % 19, anno // 100, anno % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mese_p = (h + l - 7 * m + 114) // 31
    giorno_p = ((h + l - 7 * m + 114) % 31) + 1
    festivita.append(datetime.date(anno, mese_p, giorno_p) + datetime.timedelta(days=1))
    return festivita

def assegna_fascia(row, festivita):
    if 'Ora_Pulita' in row:
        ora = int(row['Ora_Pulita']) - 1
        data_obj = row['Data_DT'].date()
    else:
        ora = row['Datetime'].hour
        data_obj = row['Datetime'].date()
        
    giorno_sett = data_obj.weekday()
    if giorno_sett == 6 or data_obj in festivita:
        return 'F3'
    if giorno_sett == 5:
        return 'F2' if 7 <= ora < 23 else 'F3'
    return 'F1' if 8 <= ora < 19 else ('F2' if (ora == 7 or 19 <= ora < 23) else 'F3')

@st.cache_data
def load_data_auto(anno):
    pattern = f"Anno {anno}*.xlsx*"
    files = glob.glob(pattern)
    if not files:
        return None
    filepath = files[0]
    if filepath.endswith('.csv'):
        df = pd.read_csv(filepath, sep=None, engine='python', on_bad_lines='skip')
    else:
        df = pd.read_excel(filepath)
    df.columns = [str(c).replace('\n', ' ').strip() for c in df.columns]
    return df

st.set_page_config(page_title="GME Multi-Year Analyzer", layout="wide")
st.title("Calcolo Spesa Energetica")

st.subheader("1. Carica Curva di Carico (15 min)")
uploaded_file = st.file_uploader("Trascina qui il file Excel o CSV della curva", type=['xlsx', 'csv'])

if uploaded_file:
    try:
        if uploaded_file.name.endswith('.csv'):
            df_carico = pd.read_csv(uploaded_file, sep=';', decimal=',', engine='python', on_bad_lines='skip')
        else:
            df_carico = pd.read_excel(uploaded_file)
        
        # LOGICA PER FORMATO ORIZZONTALE (Giorno + intervalli 00:00-00:15...)
        if 'Giorno' in df_carico.columns and any('-' in str(c) for c in df_carico.columns):
            id_vars = ['Giorno']
            value_vars = [c for c in df_carico.columns if '-' in str(c)]
            df_melted = df_carico.melt(id_vars=id_vars, value_vars=value_vars, var_name='Intervallo', value_name='kWh')
            
            # CORREZIONE: Forza Giorno e Ora a stringa per evitare l'errore ufunc 'add'
            df_melted['Giorno'] = df_melted['Giorno'].astype(str)
            df_melted['Ora_Inizio'] = df_melted['Intervallo'].str.split('-').str[0].astype(str)
            
            # Creazione Datetime
            df_melted['Datetime'] = pd.to_datetime(df_melted['Giorno'] + ' ' + df_melted['Ora_Inizio'], dayfirst=True, errors='coerce')
            
            # CORREZIONE: Forza i kWh a numerico (gestendo eventuali virgole residue o sporcizia)
            df_melted['kWh'] = pd.to_numeric(df_melted['kWh'].astype(str).str.replace(',', '.'), errors='coerce').fillna(0)
            
            df_carico = df_melted
            col_dt = 'Datetime'
            col_kwh = 'kWh'
        else:
            # Formato Verticale
            col_dt = next((c for c in df_carico.columns if any(x in str(c) for x in ['Data', 'Time', 'Date'])), None)
            col_kwh = next((c for c in df_carico.columns if any(x in str(c) for x in ['Consum', 'kWh', 'Valore'])), None)
            if col_dt:
                df_carico['Datetime'] = pd.to_datetime(df_carico[col_dt], dayfirst=True, errors='coerce')
            if col_kwh:
                df_carico[col_kwh] = pd.to_numeric(df_carico[col_kwh].astype(str).str.replace(',', '.'), errors='coerce').fillna(0)

        if not col_dt or not col_kwh:
            st.error(f"Formato file non riconosciuto. Colonne: {list(df_carico.columns)}")
        else:
            df_carico = df_carico.dropna(subset=['Datetime'])
            anno_curva = df_carico['Datetime'].dt.year.iloc[0]
            mese_curva = df_carico['Datetime'].dt.month.iloc[0]
            
            st.info(f"Rilevato periodo: {mese_curva}/{anno_curva}")

            df_raw = load_data_auto(anno_curva)
            
            if df_raw is not None:
                col_data_gme = next((c for c in df_raw.columns if 'Data' in c or 'Date' in c), None)
                col_ora_gme = next((c for c in df_raw.columns if 'Ora' in c or 'Hour' in c), None)
                col_pun = next((c for c in df_raw.columns if 'PUN' in c), None)

                df_raw['Data_DT'] = pd.to_datetime(df_raw[col_data_gme].astype(str), format='%Y%m%d', errors='coerce')
                df_pun_mese = df_raw[df_raw['Data_DT'].dt.month == mese_curva].copy()
                df_pun_mese['Ora_Pulita'] = df_pun_mese[col_ora_gme].astype(int)
                
                # Assicura che il PUN sia numerico
                df_pun_mese[col_pun] = pd.to_numeric(df_pun_mese[col_pun].astype(str).str.replace(',', '.'), errors='coerce')
                
                festivita = get_festivita_italiane(anno_curva)
                df_pun_mese['Fascia'] = df_pun_mese.apply(lambda r: assegna_fascia(r, festivita), axis=1)

                f1_pr = df_pun_mese[df_pun_mese['Fascia'] == 'F1'][col_pun].mean() / 1000
                f2_pr = df_pun_mese[df_pun_mese['Fascia'] == 'F2'][col_pun].mean() / 1000
                f3_pr = df_pun_mese[df_pun_mese['Fascia'] == 'F3'][col_pun].mean() / 1000
                f0_pr = df_pun_mese[col_pun].mean() / 1000

                df_carico['Fascia'] = df_carico.apply(lambda r: assegna_fascia(r, festivita), axis=1)
                
                consumo_tot = df_carico[col_kwh].sum()
                cons_f1 = df_carico[df_carico['Fascia'] == 'F1'][col_kwh].sum()
                cons_f2 = df_carico[df_carico['Fascia'] == 'F2'][col_kwh].sum()
                cons_f3 = df_carico[df_carico['Fascia'] == 'F3'][col_kwh].sum()

                # --- RIQUADRO 1 ---
                st.markdown("---")
                st.subheader("Riquadro 1: Calcolo su Base Monoraria (F0)")
                spesa_f0 = consumo_tot * f0_pr
                c1, c2, c3 = st.columns(3)
                c1.metric("Energia Totale (kWh)", f"{consumo_tot:,.2f}")
                c2.metric("PUN Medio F0 (€/kWh)", f"{f0_pr:.6f}")
                c3.metric("Totale Spesa F0", f"€ {spesa_f0:,.2f}")

                # --- RIQUADRO 2 ---
                st.markdown("---")
                st.subheader("Riquadro 2: Calcolo su Fasce (F1, F2, F3)")
                spesa_f1, spesa_f2, spesa_f3 = cons_f1*f1_pr, cons_f2*f2_pr, cons_f3*f3_pr
                spesa_fasce_tot = spesa_f1 + spesa_f2 + spesa_f3

                res_fasce = pd.DataFrame({
                    "Fascia": ["F1", "F2", "F3", "TOTALE"],
                    "Energia (kWh)": [cons_f1, cons_f2, cons_f3, consumo_tot],
                    "Prezzo (€/kWh)": [f1_pr, f2_pr, f3_pr, None],
                    "Totale (€)": [spesa_f1, spesa_f2, spesa_f3, spesa_fasce_tot]
                })
                st.table(res_fasce.style.format({'Energia (kWh)': '{:.2f}', 'Prezzo (€/kWh)': '{:.6f}', 'Totale (€)': '{:.2f}'}, na_rep="-"))
            else:
                st.error(f"File GME per l'anno {anno_curva} non trovato.")

    except Exception as e:
        st.error(f"Errore durante l'elaborazione del file: {e}")
