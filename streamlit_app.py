import streamlit as st
import pandas as pd
import datetime
import glob

def get_festivita_italiane(anno):
    festivita = [datetime.date(anno, 1, 1), datetime.date(anno, 1, 6), datetime.date(anno, 4, 25), datetime.date(anno, 5, 1), datetime.date(anno, 6, 2), datetime.date(anno, 8, 15), datetime.date(anno, 11, 1), datetime.date(anno, 12, 8), datetime.date(anno, 12, 25), datetime.date(anno, 12, 26)]
    a, b, c = anno % 19, anno // 100, anno % 100
    d, e = b // 4, b % 4
    f, g = (b + 8) // 25, (b - (b + 8) // 25 + 1) // 3
    h = (19 * a + b - b // 4 - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * (b % 4) + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    festivita.append(datetime.date(anno, (h + l - 7 * m + 114) // 31, ((h + l - 7 * m + 114) % 31) + 1) + datetime.timedelta(days=1))
    return festivita

def assegna_fascia(row, festivita):
    if 'Ora_Pulita' in row: ora, data_obj = int(row['Ora_Pulita']) - 1, row['Data_DT'].date()
    else: ora, data_obj = row['Datetime'].hour, row['Datetime'].date()
    gs = data_obj.weekday()
    if gs == 6 or data_obj in festivita: return 'F3'
    if gs == 5: return 'F2' if 7 <= ora < 23 else 'F3'
    return 'F1' if 8 <= ora < 19 else ('F2' if (ora == 7 or 19 <= ora < 23) else 'F3')

@st.cache_data
def load_data_auto(anno):
    files = glob.glob(f"Anno {anno}*.xlsx*")
    if not files: return None
    f = files[0]
    df = pd.read_csv(f, sep=None, engine='python', on_bad_lines='skip') if f.endswith('.csv') else pd.read_excel(f)
    df.columns = [str(c).replace('\n', ' ').strip() for c in df.columns]
    return df

st.set_page_config(page_title="GME Analyzer", layout="wide")
st.title("Calcolo Spesa Energetica")
up = st.file_uploader("Carica curva di carico (15 min)", type=['xlsx', 'csv'])
if up:
    try:
        if up.name.endswith('.csv'): df_c = pd.read_csv(up, sep=';', decimal=',', index_col=False, engine='python', on_bad_lines='skip')
        else: df_c = pd.read_excel(up)
        if 'Giorno' in df_c.columns and any('-' in str(c) for c in df_c.columns):
            iv, vv = ['Giorno'], [c for c in df_c.columns if '-' in str(c)]
            df_m = df_c.melt(id_vars=iv, value_vars=vv, var_name='Int', value_name='kWh')
            df_m['Giorno'] = df_m['Giorno'].astype(str)
            df_m['Ora'] = df_m['Int'].str.split('-').str[0].astype(str)
            df_m['Datetime'] = pd.to_datetime(df_m['Giorno'] + ' ' + df_m['Ora'], dayfirst=True, errors='coerce')
            df_m['kWh'] = pd.to_numeric(df_m['kWh'].astype(str).str.replace(',', '.'), errors='coerce').fillna(0)
            df_c = df_m
        else:
            dt_c = next((c for c in df_c.columns if any(x in str(c) for x in ['Data', 'Time', 'Date'])), None)
            k_c = next((c for c in df_c.columns if any(x in str(c) for x in ['Consum', 'kWh', 'Valore'])), None)
            if dt_c: df_c['Datetime'] = pd.to_datetime(df_c[dt_c], dayfirst=True, errors='coerce')
            if k_c: df_c['kWh'] = pd.to_numeric(df_c[k_c].astype(str).str.replace(',', '.'), errors='coerce').fillna(0)
        
        df_c = df_c.dropna(subset=['Datetime'])
        if not df_c.empty:
            anno, mese = df_c['Datetime'].dt.year.iloc[0], df_c['Datetime'].dt.month.iloc[0]
            st.info(f"Periodo rilevato: {mese}/{anno}")
            df_gme = load_data_auto(anno)
            if df_gme is not None:
                cd, co, cp = next(c for c in df_gme.columns if 'Data' in c), next(c for c in df_gme.columns if 'Ora' in c), next(c for c in df_gme.columns if 'PUN' in c)
                df_gme['Data_DT'] = pd.to_datetime(df_gme[cd].astype(str), format='%Y%m%d', errors='coerce')
                df_p = df_gme[df_gme['Data_DT'].dt.month == mese].copy()
                if not df_p.empty:
                    df_p['Ora_Pulita'] = df_p[co].astype(int)
                    df_p[cp] = pd.to_numeric(df_p[cp].astype(str).str.replace(',', '.'), errors='coerce')
                    fest = get_festivita_italiane(anno)
                    df_p['Fascia'] = df_p.apply(lambda r: assegna_fascia(r, fest), axis=1)
                    p1, p2, p3, p0 = df_p[df_p['Fascia']=='F1'][cp].mean()/1000, df_p[df_p['Fascia']=='F2'][cp].mean()/1000, df_p[df_p['Fascia']=='F3'][cp].mean()/1000, df_p[cp].mean()/1000
                    df_c['Fascia'] = df_c.apply(lambda r: assegna_fascia(r, fest), axis=1)
                    ct, c1, c2, c3 = df_c['kWh'].sum(), df_c[df_c['Fascia']=='F1']['kWh'].sum(), df_c[df_c['Fascia']=='F2']['kWh'].sum(), df_c[df_c['Fascia']=='F3']['kWh'].sum()
                    
                    st.subheader("Riquadro 1: Monoraria (F0)")
                    s0 = ct * p0
                    st.write(f"**Energia Totale:** {ct:,.2f} kWh".replace(',', 'X').replace('.', ',').replace('X', '.'))
                    st.write(f"**PUN F0:** {p0:.6f} €/kWh".replace('.', ','))
                    st.write(f"**Totale Spesa F0:** € {s0:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
                    
                    st.subheader("Riquadro 2: Fasce (F1, F2, F3)")
                    s1, s2, s3 = c1*p1, c2*p2, c3*p3
                    res = pd.DataFrame({"Fascia":["F1","F2","F3","TOTALE"],"Energia (kWh)":[c1,c2,c3,ct],"Prezzo (€/kWh)":[p1,p2,p3,None],"Totale (€)":[s1,s2,s3,s1+s2+s3]})
                    
                    def fmt_it(val):
                        if pd.isna(val): return "-"
                        return f"{val:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                    def fmt_prezzo(val):
                        if pd.isna(val): return "-"
                        return f"{val:.6f}".replace('.', ',')

                    st.table(res.style.format({'Energia (kWh)': fmt_it, 'Prezzo (€/kWh)': fmt_prezzo, 'Totale (€)': fmt_it}))
            else: st.error(f"File GME {anno} non trovato.")
    except Exception as e: st.error(f"Errore: {e}")
