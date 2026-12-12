import streamlit as st
import pandas as pd
import numpy as np
import glob

st.set_page_config(page_title="Süper Analiz Motoru", page_icon="⚽", layout="wide")

LIG_ISIMLERI = {
    "E0": "İngiltere Premier Lig", "E1": "İngiltere Championship",
    "E2": "İngiltere League 1", "E3": "İngiltere League 2",
    "SP1": "İspanya La Liga", "SP2": "İspanya La Liga 2",
    "D1": "Almanya Bundesliga", "D2": "Almanya Bundesliga 2",
    "I1": "İtalya Serie A", "I2": "İtalya Serie B",
    "F1": "Fransa Ligue 1", "F2": "Fransa Ligue 2",
    "N1": "Hollanda Eredivisie", "B1": "Belçika Pro League",
    "P1": "Portekiz Primeira Liga", "T1": "Türkiye Süper Lig",
    "G1": "Yunanistan Süper Lig", "SC0": "İskoçya Premiership"
}

def format_lig(code):
    return f"{code} - {LIG_ISIMLERI[code]}" if code in LIG_ISIMLERI else code

col_title, col_ref = st.columns([5, 1])
with col_title:
    st.title("⚽ Süper Analiz Motoru")
with col_ref:
    st.write("")
    if st.button("🔄 Yenile", help="GitHub'daki yeni fikstürü anında çeker", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

repo_excels = glob.glob("*.xlsx") + glob.glob("*.xls")
auto_data = [f for f in repo_excels if "fixture" not in f.lower()]
auto_fixtures = [f for f in repo_excels if "fixture" in f.lower()]

with st.expander("📂 Dosya Durumu & Filtreler", expanded=False):
    st.caption(f"📁 Otomatik Algılanan Arşiv: `{', '.join(auto_data) if auto_data else 'Yok'}`")
    st.caption(f"📅 Otomatik Algılanan Fikstür: `{', '.join(auto_fixtures) if auto_fixtures else 'Yok'}`")
    col1, col2 = st.columns(2)
    with col1:
        up_data = st.file_uploader("Ek Sezon Verisi", type=["xlsx", "xls"], accept_multiple_files=True)
    with col2:
        up_fix = st.file_uploader("Ek Fikstür", type=["xlsx", "xls"], accept_multiple_files=True)
    oran_sadece_2026 = st.checkbox("Oran Analizinde Sadece 2026 Maçlarını Kullan", value=True)

data_files = up_data if up_data else auto_data
fixture_files = up_fix if up_fix else auto_fixtures

@st.cache_data(ttl=86400)
def load_all_data(files_key, _files):
    all_dfs = {}
    raw_list = []
    for file in _files:
        excel = pd.ExcelFile(file)
        for sheet in excel.sheet_names:
            df = pd.read_excel(file, sheet_name=sheet)
            if 'FTHG' in df.columns and 'FTAG' in df.columns:
                df_played = df.dropna(subset=['HomeTeam', 'AwayTeam', 'FTHG', 'FTAG']).copy()
                if len(df_played) > 0:
                    df_played['Date_dt'] = pd.to_datetime(df_played['Date'], dayfirst=True, errors='coerce')
                    df_played = df_played.sort_values('Date_dt').reset_index(drop=True)
                    all_dfs[sheet] = df_played
                    raw_list.append(df_played)
    
    combined_df = pd.concat(raw_list, ignore_index=True) if raw_list else pd.DataFrame()
    if not combined_df.empty:
        combined_df['Toplam_Gol'] = combined_df['FTHG'] + combined_df['FTAG']
        if 'HTHG' in combined_df.columns and 'HTAG' in combined_df.columns:
            combined_df['IY_Gol'] = combined_df['HTHG'] + combined_df['HTAG']
            combined_df['IY_05'] = combined_df['IY_Gol'].apply(lambda x: 'İY 0.5 ÜST' if pd.notna(x) and x > 0.5 else ('İY 0.5 ALT' if pd.notna(x) else np.nan))
        else:
            combined_df['IY_05'] = np.nan
            
        combined_df['AU_15'] = combined_df['Toplam_Gol'].apply(lambda x: '1.5 ÜST' if x > 1.5 else '1.5 ALT')
        combined_df['AU_25'] = combined_df['Toplam_Gol'].apply(lambda x: '2.5 ÜST' if x > 2.5 else '2.5 ALT')
        combined_df['AU_35'] = combined_df['Toplam_Gol'].apply(lambda x: '3.5 ÜST' if x > 3.5 else 'YOK')
        combined_df['KG'] = combined_df.apply(lambda r: 'KG VAR' if (r['FTHG'] > 0 and r['FTAG'] > 0) else 'KG YOK', axis=1)
        
    return all_dfs, combined_df
@st.cache_data(ttl=3600)
def load_fixtures(files_key, _files):
    fix_list = []
    for f in _files:
        xls = pd.ExcelFile(f)
        for sh in xls.sheet_names:
            fdf = pd.read_excel(f, sheet_name=sh)
            if 'HomeTeam' not in fdf.columns and 'Home' in fdf.columns:
                fdf = fdf.rename(columns={'Home': 'HomeTeam', 'Away': 'AwayTeam'})
            if 'HomeTeam' in fdf.columns and 'AwayTeam' in fdf.columns:
                if 'B365H' not in fdf.columns and 'PSH' in fdf.columns:
                    fdf = fdf.rename(columns={'PSH': 'B365H', 'PSD': 'B365D', 'PSA': 'B365A'})
                if 'Div' not in fdf.columns:
                    fdf['Div'] = sh
                fdf = fdf.loc[:, ~fdf.columns.duplicated()].copy()
                fix_list.append(fdf)
    if not fix_list:
        return pd.DataFrame()
    bulten = pd.concat(fix_list, ignore_index=True, sort=False).dropna(subset=['HomeTeam', 'AwayTeam'])
    bulten['HomeTeam'] = bulten['HomeTeam'].astype(str).str.strip()
    bulten['AwayTeam'] = bulten['AwayTeam'].astype(str).str.strip()
    bulten = bulten.drop_duplicates(subset=['HomeTeam', 'AwayTeam'])
    bulten['Siralama_Tarihi'] = pd.to_datetime(bulten['Date'], dayfirst=True, errors='coerce')
    bulten['Date_Str'] = bulten['Siralama_Tarihi'].dt.strftime('%Y-%m-%d').fillna(bulten['Date'].astype(str).str[:10])
    bulten['Siralama_Saati'] = bulten['Time'].fillna('00:00').astype(str).str[:5] if 'Time' in bulten.columns else '00:00'
    return bulten.sort_values(by=['Siralama_Tarihi', 'Siralama_Saati'], ascending=[True, True], na_position='last').reset_index(drop=True)

INDEX_COLS = [
    '💎 Mutlak Gol Kesişimi (Tempo x Savunma Zaafiyeti)',
    '🔒 Mutlak Kısır / Kilit Kesişimi (Kilit x Kısır Döngü)',
    '🎯 Çift Taraflı Gol Fırtınası (3-3 / +3.5)',
    '⚠️ Favori Tuzağı / Sürpriz Direnci',
    '🛡️ Ezici Hakimiyet (Net Taraf)',
    '⚡ Erken Kopan Maç (İY Patlaması)',
    '🔄 Geç Açılan / 2. Yarı Çözülmesi',
    '🧱 Kısır Döngü / 0-0 Kilidi',
    'Kontrol Endeksi (Topa Hakim)', 'Topu Rakibe Bırakan / Kontra',
    'Yüksek Tempolu Oyun (Pace)', 'xG Hücum Baskısı',
    'Şut Kalitesi / İsabet', 'Son 5 Maç Form İvmesi',
    'Oran Sapması / Değer', 'Açık Oyun / Geçiş Hücumu',
    'Deplasman Direnci (Away)', 'Ev Sahibi Kalesi (Home)',
    'İlk Yarı Hareketlilik', 'İkinci Yarı Çözülmesi',
    'Yüksek Pres / Sertlik', 'Duran Top / Korner Baskısı',
    'Kilit / Kısır Maç', 'Savunma Zaafiyeti'
]

def calculate_team_indices(df):
    teams = pd.unique(df[['HomeTeam', 'AwayTeam']].values.ravel('K'))
    teams = [t for t in teams if pd.notna(t)]
    h_odds_col = next((c for c in ['B365H', 'AvgH', 'PSH', 'BWH'] if c in df.columns), None)
    a_odds_col = h_odds_col[:-1] + 'A' if h_odds_col else None
    
    stats = []
    for team in teams:
        hg = df[df['HomeTeam'] == team]
        ag = df[df['AwayTeam'] == team]
        tot_g_cnt = len(hg) + len(ag)
        if tot_g_cnt == 0:
            continue
        gf = hg['FTHG'].sum() + ag['FTAG'].sum()
        ga = hg['FTAG'].sum() + ag['FTHG'].sum()
        ht_gf = (hg['HTHG'].sum() + ag['HTAG'].sum()) if 'HTHG' in df.columns else 0
        ht_ga = (hg['HTAG'].sum() + ag['HTHG'].sum()) if 'HTHG' in df.columns else 0
        sh_gf, sh_ga = max(0, gf - ht_gf), max(0, ga - ht_ga)
        
        hs = hg['HS'].sum() if 'HS' in df.columns else 0
        as_ = ag['AS'].sum() if 'AS' in df.columns else 0
        hs_ag = hg['AS'].sum() if 'AS' in df.columns else 0
        as_ag = ag['HS'].sum() if 'HS' in df.columns else 0
        hst = hg['HST'].sum() if 'HST' in df.columns else 0
        ast = ag['AST'].sum() if 'AST' in df.columns else 0
        hst_ag = hg['AST'].sum() if 'AST' in df.columns else 0
        ast_ag = ag['HST'].sum() if 'HST' in df.columns else 0
        hc = hg['HC'].sum() if 'HC' in df.columns else 0
        ac = ag['AC'].sum() if 'AC' in df.columns else 0
        hc_ag = hg['AC'].sum() if 'AC' in df.columns else 0
        ac_ag = ag['HC'].sum() if 'HC' in df.columns else 0
        hf = hg['HF'].sum() if 'HF' in df.columns else 0
        af = ag['AF'].sum() if 'AF' in df.columns else 0
        hy = hg['HY'].sum() if 'HY' in df.columns else 0
        ay = ag['AY'].sum() if 'AY' in df.columns else 0
        tot_s = (hs + as_ + hs_ag + as_ag) / tot_g_cnt
        tot_sot = (hst + ast + hst_ag + ast_ag) / tot_g_cnt
        tot_g = (gf + ga) / tot_g_cnt
        shot_dom = (hs + as_) / max(1, (hs + as_ + hs_ag + as_ag))
        sot_dom = (hst + ast) / max(1, (hst + ast + hst_ag + ast_ag))
        corner_dom = (hc + ac) / max(1, (hc + ac + hc_ag + ac_ag))
        shot_quality = ((hst + ast) / max(1, (hs + as_))) * 100
        low_poss_counter = ((1.0 - (shot_dom * 0.6 + corner_dom * 0.4)) * 70) + (shot_quality * 0.3)
        
        all_t = df[(df['HomeTeam'] == team) | (df['AwayTeam'] == team)].tail(5)
        is_h_mask = (all_t['HomeTeam'] == team)
        rec_g = (all_t['FTHG'].where(is_h_mask, all_t['FTAG'])).mean() if len(all_t) > 0 else 0
        rec_sot = (all_t['HST'].where(is_h_mask, all_t['AST'])).mean() if ('HST' in df.columns and len(all_t) > 0) else 0
        momentum_raw = (rec_sot * 0.6 + rec_g * 2.0) - ((hst + ast) / tot_g_cnt * 0.4 + (gf / tot_g_cnt) * 1.2)
        
        away_pts = sum(3 if r['FTAG'] > r['FTHG'] else (1 if r['FTAG'] == r['FTHG'] else 0) for _, r in ag.iterrows()) / max(1, len(ag))
        home_pts = sum(3 if r['FTHG'] > r['FTAG'] else (1 if r['FTHG'] == r['FTHG'] else 0) for _, r in hg.iterrows()) / max(1, len(hg))
        
        odds_val_raw = 0.0
        avg_imp = 0.4
        if h_odds_col and a_odds_col:
            h_imp = (1.0 / hg[h_odds_col].replace(0, np.nan)).mean() if len(hg) > 0 else np.nan
            a_imp = (1.0 / ag[a_odds_col].replace(0, np.nan)).mean() if len(ag) > 0 else np.nan
            vals = [v for v in [h_imp, a_imp] if pd.notna(v)]
            avg_imp = sum(vals) / len(vals) if vals else 0.4
            odds_val_raw = (sot_dom * 100) - (avg_imp * 100)

        btts_rate = (sum(1 for _, r in hg.iterrows() if r['FTHG'] > 0 and r['FTAG'] > 0) + sum(1 for _, r in ag.iterrows() if r['FTHG'] > 0 and r['FTAG'] > 0)) / tot_g_cnt
        over35_rate = (sum(1 for _, r in hg.iterrows() if (r['FTHG'] + r['FTAG']) > 3.5) + sum(1 for _, r in ag.iterrows() if (r['FTHG'] + r['FTAG']) > 3.5)) / tot_g_cnt
        goal_storm_raw = ((gf / tot_g_cnt) * (ga / tot_g_cnt)) * 10 + (btts_rate * 40) + (over35_rate * 50)
        trap_raw = ((1.0 - avg_imp) * 40) + ((ga / tot_g_cnt) * 20) + (sot_dom * 30)
        dominance_raw = ((gf - ga) / tot_g_cnt) * 20 + (sot_dom * 60) + ((home_pts + away_pts) * 10)
        early_burst_raw = ((ht_gf + ht_ga) / tot_g_cnt) * 50 + ((ht_gf * ht_ga) / max(1, tot_g_cnt)) * 15
        late_surge_raw = (((sh_gf + sh_ga) - (ht_gf + ht_ga)) / tot_g_cnt) * 40 + ((sh_gf + sh_ga) / tot_g_cnt) * 30
        sterile_lock_raw = 100.0 / max(0.3, (tot_g * 3.0) + (btts_rate * 40) + (tot_sot * 0.5))
        pace_raw = tot_s * 0.45 + tot_sot * 0.9 + tot_g * 3.5
        leak_raw = ((hst_ag + ast_ag) * 0.4 + ga * 1.5) / tot_g_cnt
        lock_raw = 100.0 / max(0.5, tot_g * 2.5 + tot_sot * 0.4)
            
        stats.append({
            'Team': team,
            'Storm_Raw': goal_storm_raw,
            'Trap_Raw': trap_raw,
            'Dom_Raw': dominance_raw,
            'Early_Raw': early_burst_raw,
            'Late_Raw': late_surge_raw,
            'Sterile_Raw': sterile_lock_raw,
            'Control_Raw': (shot_dom * 0.45 + sot_dom * 0.35 + corner_dom * 0.20) * 100,
            'Counter_Raw': low_poss_counter,
            'Pace_Raw': pace_raw,
            'xG_Raw': ((hst + ast) * 0.4 + (hc + ac) * 0.15 + gf * 0.8) / tot_g_cnt,
            'ShotQ_Raw': shot_quality, 'Mom_Raw': momentum_raw, 'OddsV_Raw': odds_val_raw,
            'Trans_Raw': ((hst + ast) * 0.5 + (hst_ag + ast_ag) * 0.5) / tot_g_cnt,
            'AwayRes_Raw': away_pts * 25 + (ag['FTAG'].mean() if len(ag) > 0 else 0) * 15,
            'HomeFort_Raw': home_pts * 25 - (hg['FTAG'].mean() if len(hg) > 0 else 0) * 15,
            'H1_Raw': (ht_gf + ht_ga) / tot_g_cnt, 'H2_Raw': (sh_gf + sh_ga) / tot_g_cnt,
            'Press_Raw': ((hf + af) + (hy + ay) * 2.5) / tot_g_cnt,
            'Corner_Raw': (hc + ac + hc_ag + ac_ag) / tot_g_cnt,
            'Lock_Raw': lock_raw,
            'Leak_Raw': leak_raw
        })
        
    stats_df = pd.DataFrame(stats)
    def normalize(col):
        if col.max() == col.min():
            return 50.0
        return round(((col - col.min()) / (col.max() - col.min())) * 100, 1)

    stats_df['🎯 Çift Taraflı Gol Fırtınası (3-3 / +3.5)'] = normalize(stats_df['Storm_Raw'])
    stats_df['⚠️ Favori Tuzağı / Sürpriz Direnci'] = normalize(stats_df['Trap_Raw'])
    stats_df['🛡️ Ezici Hakimiyet (Net Taraf)'] = normalize(stats_df['Dom_Raw'])
    stats_df['⚡ Erken Kopan Maç (İY Patlaması)'] = normalize(stats_df['Early_Raw'])
    stats_df['🔄 Geç Açılan / 2. Yarı Çözülmesi'] = normalize(stats_df['Late_Raw'])
    stats_df['🧱 Kısır Döngü / 0-0 Kilidi'] = normalize(stats_df['Sterile_Raw'])
    stats_df['Kontrol Endeksi (Topa Hakim)'] = normalize(stats_df['Control_Raw'])
    stats_df['Topu Rakibe Bırakan / Kontra'] = normalize(stats_df['Counter_Raw'])
    stats_df['Yüksek Tempolu Oyun (Pace)'] = normalize(stats_df['Pace_Raw'])
    stats_df['xG Hücum Baskısı'] = normalize(stats_df['xG_Raw'])
    stats_df['Şut Kalitesi / İsabet'] = normalize(stats_df['ShotQ_Raw'])
    stats_df['Son 5 Maç Form İvmesi'] = normalize(stats_df['Mom_Raw'])
    stats_df['Oran Sapması / Değer'] = normalize(stats_df['OddsV_Raw'])
    stats_df['Açık Oyun / Geçiş Hücumu'] = normalize(stats_df['Trans_Raw'])
    stats_df['Deplasman Direnci (Away)'] = normalize(stats_df['AwayRes_Raw'])
    stats_df['Ev Sahibi Kalesi (Home)'] = normalize(stats_df['HomeFort_Raw'])
    stats_df['İlk Yarı Hareketlilik'] = normalize(stats_df['H1_Raw'])
    stats_df['İkinci Yarı Çözülmesi'] = normalize(stats_df['H2_Raw'])
    stats_df['Yüksek Pres / Sertlik'] = normalize(stats_df['Press_Raw'])
    stats_df['Duran Top / Korner Baskısı'] = normalize(stats_df['Corner_Raw'])
    stats_df['Kilit / Kısır Maç'] = normalize(stats_df['Lock_Raw'])
    stats_df['Savunma Zaafiyeti'] = normalize(stats_df['Leak_Raw'])

    stats_df['💎 Mutlak Gol Kesişimi (Tempo x Savunma Zaafiyeti)'] = round((stats_df['Yüksek Tempolu Oyun (Pace)'] * 0.45 + stats_df['Savunma Zaafiyeti'] * 0.35 + stats_df['🎯 Çift Taraflı Gol Fırtınası (3-3 / +3.5)'] * 0.20), 1)
    stats_df['🔒 Mutlak Kısır / Kilit Kesişimi (Kilit x Kısır Döngü)'] = round((stats_df['Kilit / Kısır Maç'] * 0.50 + stats_df['🧱 Kısır Döngü / 0-0 Kilidi'] * 0.50), 1)
    return stats_df.set_index('Team')

def calc_poisson_xg(df_played, home, away):
    avg_h = max(0.8, df_played['FTHG'].mean())
    avg_a = max(0.6, df_played['FTAG'].mean())
    hg = df_played[df_played['HomeTeam'] == home]
    ag = df_played[df_played['AwayTeam'] == away]
    if len(hg) < 2 or len(ag) < 2:
        return 2.5
    exp_h = (hg['FTHG'].mean() / avg_h) * (ag['FTHG'].mean() / avg_h) * avg_h
    exp_a = (ag['FTAG'].mean() / avg_a) * (hg['FTAG'].mean() / avg_a) * avg_a
    return round(exp_h + exp_a, 2)
def get_filtered_matches(df_played, indices_df, team, index_name, threshold, venue="Tümü"):
    if venue == "Sadece İç Saha":
        team_matches = df_played[df_played['HomeTeam'] == team].copy()
    elif venue == "Sadece Deplasman":
        team_matches = df_played[df_played['AwayTeam'] == team].copy()
    else:
        team_matches = df_played[(df_played['HomeTeam'] == team) | (df_played['AwayTeam'] == team)].copy()
        
    filtered_rows = []
    for _, row in team_matches.iterrows():
        is_home = row['HomeTeam'] == team
        opp = row['AwayTeam'] if is_home else row['HomeTeam']
        if opp not in indices_df.index:
            continue
        opp_score = float(indices_df.loc[opp, index_name])
        if opp_score >= threshold:
            ht_g = (int(row['HTHG']) + int(row['HTAG'])) if pd.notna(row.get('HTHG')) else -1
            ht_score = f"{int(row['HTHG'])}-{int(row['HTAG'])}" if ht_g >= 0 else "-"
            ft_score = f"{int(row['FTHG'])}-{int(row['FTAG'])}"
            total_goals = int(row['FTHG']) + int(row['FTAG'])
            btts = "Yes" if (row['FTHG'] > 0 and row['FTAG'] > 0) else "No"
            over25 = "Yes" if total_goals > 2.5 else "No"
            team_g = int(row['FTHG']) if is_home else int(row['FTAG'])
            opp_g = int(row['FTAG']) if is_home else int(row['FTHG'])
            res_code = "W" if team_g > opp_g else ("D" if team_g == opp_g else "L")
            filtered_rows.append({
                'Date': str(row['Date'])[:10],
                'Match': f"{row['HomeTeam']} vs {row['AwayTeam']}",
                'Halftime': ht_score, 'Full time': ft_score,
                'Result': res_code, 'BTTS': btts, 'Over 2.5': over25,
                'Opp. Index': round(opp_score, 1), '_total_goals': total_goals, '_ht_goals': ht_g
            })
    return pd.DataFrame(filtered_rows)

@st.cache_data(ttl=86400)
def build_engine_cache(cache_key, _leagues_dict):
    all_idx = {lg: calculate_team_indices(df) for lg, df in _leagues_dict.items()}
    combo_stats = {}
    match_logs = []
    for lg_code, bt_df in _leagues_dict.items():
        if len(bt_df) > 30:
            start_i = max(25, len(bt_df) - 10)
            for i in range(start_i, len(bt_df)):
                past = bt_df.iloc[:i]
                curr = bt_df.iloc[i]
                curr_idx = calculate_team_indices(past)
                h, a = curr['HomeTeam'], curr['AwayTeam']
                if h in curr_idx.index and a in curr_idx.index:
                    tot_g = int(curr['FTHG']) + int(curr['FTAG'])
                    ht_tot = (int(curr['HTHG']) + int(curr['HTAG'])) if pd.notna(curr.get('HTHG')) else -1
                    is_btts = (curr['FTHG'] > 0 and curr['FTAG'] > 0)
                    ft_str = f"{int(curr['FTHG'])}-{int(curr['FTAG'])}"
                    dt_str = str(curr['Date'])[:10]
                    for idx_name in INDEX_COLS:
                        for tm, op, is_h in [(h, a, True), (a, h, False)]:
                            if curr_idx.loc[op, idx_name] >= 68:
                                r_hist = get_filtered_matches(past, curr_idx, tm, idx_name, 68)
                                if len(r_hist) >= 3:
                                    ht_v = r_hist[r_hist['_ht_goals'] >= 0]
                                    checks = [
                                        ('1.5 Üst', (r_hist['_total_goals'] > 1.5).mean(), tot_g > 1.5),
                                        ('2.5 Üst', (r_hist['Over 2.5'] == 'Yes').mean(), tot_g > 2.5),
                                        ('2.5 Alt', (r_hist['Over 2.5'] == 'No').mean(), tot_g < 2.5),
                                        ('KG Var', (r_hist['BTTS'] == 'Yes').mean(), is_btts),
                                        ('1X / X2', (r_hist['Result'] != 'L').mean(), (curr['FTHG'] >= curr['FTAG']) if is_h else (curr['FTAG'] >= curr['FTHG'])),
                                        ('MS 1/2', (r_hist['Result'] == 'W').mean(), (curr['FTHG'] > curr['FTAG']) if is_h else (curr['FTAG'] > curr['FTHG']))
                                    ]
                                    if len(ht_v) >= 3 and ht_tot >= 0:
                                        checks.append(('İY 0.5 Üst', (ht_v['_ht_goals'] > 0).mean(), ht_tot > 0))
                                    for p_name, rate, actual_hit in checks:
                                        if rate >= 0.78:
                                            c_key = (idx_name, p_name)
                                            if c_key not in combo_stats:
                                                combo_stats[c_key] = {'hits': 0, 'tot': 0}
                                            combo_stats[c_key]['tot'] += 1
                                            if actual_hit:
                                                combo_stats[c_key]['hits'] += 1
                                            match_logs.append({
                                                'Lig': lg_code, 'Tarih': dt_str, 'Maç': f"{h} vs {a}",
                                                'Endeks': idx_name, 'Tahmin': p_name,
                                                'Skor': ft_str, 'Durum': '✅ TUTTU' if actual_hit else '❌ YATTI'
                                            })
    winners = {}
    summary_rows = []
    for (idx_n, p_n), d in combo_stats.items():
        if d['tot'] >= 4:
            pct = round((d['hits'] / d['tot']) * 100, 1)
            summary_rows.append({'Endeks': idx_n, 'Tercih': p_n, 'Test': d['tot'], 'Tutan': d['hits'], 'Başarı (%)': pct})
            if pct >= 70.0:
                winners[(idx_n, p_n)] = pct
    return all_idx, winners, pd.DataFrame(summary_rows), pd.DataFrame(match_logs)
def run_odds_memory_analysis(bulten_df, arsiv_df):
    oran_sutunlari = [
        'B365>2.5', 'B365<2.5', 'B365AHH', 'B365AHA',
        'Avg>2.5', 'Avg<2.5', 'Max>2.5', 'Max<2.5', 'AvgH', 'AvgA'
    ]
    oran_etiketleri = {
        'B365>2.5': 'Bet365 2.5 Üst', 'B365<2.5': 'Bet365 2.5 Alt',
        'B365AHH': 'Handikap Ev', 'B365AHA': 'Handikap Dep',
        'Avg>2.5': 'Ort. 2.5 Üst', 'Avg<2.5': 'Ort. 2.5 Alt',
        'Max>2.5': 'Max 2.5 Üst', 'Max<2.5': 'Max 2.5 Alt',
        'AvgH': 'Ort. Ev Açılış', 'AvgA': 'Ort. Dep Açılış'
    }
    sonuc_sutunlari = ['AU_15', 'AU_25', 'AU_35', 'IY_05', 'KG']
    kategori_esikleri = {'AU_15': 92, 'AU_25': 80, 'AU_35': 80, 'IY_05': 88, 'KG': 100}
    min_mac = 15
    min_mac_arti6 = 6
    min_arti6_yuzde = 30
    
    results = {}
    for _, mac in bulten_df.iterrows():
        mac_key = f"{mac['HomeTeam']} vs {mac['AwayTeam']}"
        en_iyi = {k: ("", 0, "") for k in sonuc_sutunlari}
        kanit_listesi = []
        arti_6_notlari = []
        
        for o_sutun in oran_sutunlari:
            deger = mac.get(o_sutun)
            if pd.isna(deger) or o_sutun not in arsiv_df.columns:
                continue
            gecmis = arsiv_df[arsiv_df[o_sutun] == deger]
            toplam = len(gecmis)
            etiket = oran_etiketleri.get(o_sutun, o_sutun)

            if toplam >= min_mac_arti6:
                arti_6_sayisi = (gecmis['Toplam_Gol'] >= 6).sum()
                arti_6_oran = (arti_6_sayisi / toplam) * 100
                if arti_6_sayisi > 0 and arti_6_oran >= min_arti6_yuzde:
                    arti_6_notlari.append((arti_6_oran, f"+6 Gol İhtimali: {etiket} ({deger}) -> {toplam} maçta {arti_6_sayisi} kez (%{arti_6_oran:.0f})"))

            if toplam >= min_mac:
                for s in sonuc_sutunlari:
                    esik = kategori_esikleri[s]
                    for tahmin, tutan in gecmis[s].dropna().value_counts().items():
                        if tahmin == 'YOK':
                            continue
                        yuzde = (tutan / toplam) * 100
                        if yuzde >= esik:
                            metin = f"{etiket} ({deger}): {toplam}/{tutan} '{tahmin}' (%{yuzde:.0f})"
                            kanit_listesi.append((yuzde, toplam, metin))
                            if yuzde > en_iyi[s][1]:
                                en_iyi[s] = (f"{tahmin} (%{yuzde:.0f})", yuzde, tahmin)
                                
        tahmin_etiketleri = [v[0] for v in en_iyi.values() if v[0]]
        saf_tahminler = [v[2] for v in en_iyi.values() if v[2]]
        kanit_listesi.sort(key=lambda x: (x[0], x[1]), reverse=True)
        arti_6_notlari.sort(key=lambda x: x[0], reverse=True)
        
        if tahmin_etiketleri or arti_6_notlari:
            results[mac_key] = {
                'mac_row': mac,
                'etiketler': tahmin_etiketleri,
                'saf_tahminler': saf_tahminler,
                'kanitlar': list(dict.fromkeys([x[2] for x in kanit_listesi]))[:2],
                'arti_6': [x[1] for x in arti_6_notlari]
            }
    return results

def normalize_pred(p):
    return p.upper().replace("Ü", "U").replace("İ", "I").strip()

def style_table(val):
    if val in ['Yes', 'W']:
        return 'background-color: #a8e6cf; color: black; font-weight: bold;'
    elif val in ['No', 'L']:
        return 'background-color: #ff8b94; color: black;'
    elif val == 'D':
        return 'background-color: #dcedc1; color: black; font-weight: bold;'
    elif val == '?':
        return 'background-color: #fff3cd; color: black; font-weight: bold;'
    return ''
@st.cache_data(ttl=3600)
def compute_daily_predictions(cache_key, _fixtures_df, _all_leagues_data, _all_indices, _winning_combos, _arsiv_for_odds):
    opportunities = []
    for _, row in _fixtures_df.iterrows():
        div = str(row.get('Div', '')).strip()
        home, away, m_date = row['HomeTeam'], row['AwayTeam'], row['Date_Str']
        target_div = div if div in _all_leagues_data else None
        if not target_div:
            for lg_key, idx_df in _all_indices.items():
                if home in idx_df.index and away in idx_df.index:
                    target_div = lg_key
                    break
        if target_div and home in _all_indices[target_div].index and away in _all_indices[target_div].index:
            df_lg, idx_lg = _all_leagues_data[target_div], _all_indices[target_div]
            poisson_xg = calc_poisson_xg(df_lg, home, away)
            for analyzed_team, opp_team, is_h in [(home, away, True), (away, home, False)]:
                for idx_name in INDEX_COLS:
                    opp_val = float(idx_lg.loc[opp_team, idx_name])
                    if opp_val >= 68:
                        res = get_filtered_matches(df_lg, idx_lg, analyzed_team, idx_name, 68, "Tümü")
                        tot = len(res)
                        if tot >= 3:
                            btts_yes = (res['BTTS'] == 'Yes').sum()
                            o25_yes = (res['Over 2.5'] == 'Yes').sum()
                            o15_yes = (res['_total_goals'] > 1.5).sum()
                            u25_yes = (res['Over 2.5'] == 'No').sum()
                            wins = (res['Result'] == 'W').sum()
                            unb = (res['Result'] != 'L').sum()
                            ht_v = res[res['_ht_goals'] >= 0]
                            ht05_yes = (ht_v['_ht_goals'] > 0).sum() if len(ht_v) > 0 else 0
                            avg_g = round(res['_total_goals'].mean(), 2)
                            
                            checks = [
                                ('1.5 Üst', '1.5 Üst', o15_yes, round((o15_yes / tot) * 100), poisson_xg >= 2.25),
                                ('2.5 Üst', '2.5 Üst', o25_yes, round((o25_yes / tot) * 100), poisson_xg >= 2.65 and avg_g >= 2.75),
                                ('2.5 Alt', '2.5 Alt', u25_yes, round((u25_yes / tot) * 100), poisson_xg <= 2.15 and avg_g <= 2.05),
                                ('KG Var', 'KG Var', btts_yes, round((btts_yes / tot) * 100), poisson_xg >= 2.55 and avg_g >= 2.65),
                                ('1X' if is_h else 'X2', '1X / X2', unb, round((unb / tot) * 100), True),
                                ('MS 1' if is_h else 'MS 2', 'MS 1/2', wins, round((wins / tot) * 100), True)
                            ]
                            if len(ht_v) >= 3:
                                checks.append(('İY 0.5 Üst', 'İY 0.5 Üst', ht05_yes, round((ht05_yes / len(ht_v)) * 100), poisson_xg >= 2.35))
                            for display_pref, bt_key, cnt, pct, p_ok in checks:
                                if (idx_name, bt_key) in _winning_combos and pct >= 75 and p_ok:
                                    bt_acc = _winning_combos[(idx_name, bt_key)]
                                    opportunities.append({
                                        'Lig': target_div, 'Tarih': m_date, 'Maç': f"{home} vs {away}",
                                        'Analiz Edilen': f"{analyzed_team} ({'Ev' if is_h else 'Dep'})",
                                        'Tercih': display_pref, 'Seri': f"{cnt}/{tot} (%{pct})",
                                        'Poisson xG': poisson_xg,
                                        '_div': target_div, '_team': analyzed_team, '_opp_val': opp_val,
                                        '_idx': idx_name, '_cnt': cnt, '_tot': tot, '_bt_acc': bt_acc, '_pct': pct,
                                        '_wins': wins, '_o25_yes': o25_yes
                                    })
    opp_df = pd.DataFrame(opportunities).sort_values(by=['_bt_acc', '_pct'], ascending=[False, False]).drop_duplicates(subset=['Maç']) if opportunities else pd.DataFrame()
    odds_results = run_odds_memory_analysis(_fixtures_df, _arsiv_for_odds)
    return opp_df, odds_results

if data_files:
    d_key = str([getattr(f, 'name', str(f)) for f in data_files])
    f_key = str([getattr(f, 'name', str(f)) for f in fixture_files]) if fixture_files else "none"
    
    all_leagues_data, combined_arsiv = load_all_data(d_key, data_files)
    all_indices, winning_combos, bt_summary_df, bt_logs_df = build_engine_cache(f"{d_key}_v24", all_leagues_data)
    
    arsiv_for_odds = combined_arsiv[combined_arsiv['Date_dt'].dt.year == 2026].copy() if oran_sadece_2026 else combined_arsiv.copy()
    fixtures_df = load_fixtures(f_key, fixture_files) if fixture_files else pd.DataFrame()
    
    if not fixtures_df.empty:
        avail_dates = sorted(fixtures_df['Date_Str'].unique().tolist())
        selected_dates = st.multiselect("📅 Tarih Filtresi:", avail_dates, default=avail_dates)
        if selected_dates:
            fixtures_df = fixtures_df[fixtures_df['Date_Str'].isin(selected_dates)]
            
        st.caption(f"📊 Arşiv: {len(combined_arsiv)} maç (Oran Havuzu: {len(arsiv_for_odds)}) | 📅 Bülten: {len(fixtures_df)} maç | 🤖 Aktif Taktik Sistemi: {len(winning_combos)}")
        pred_key = f"{d_key}_v24_{f_key}_{str(selected_dates)}_{oran_sadece_2026}_p6"
        opp_df, odds_results = compute_daily_predictions(pred_key, fixtures_df, all_leagues_data, all_indices, winning_combos, arsiv_for_odds)
        tab_super, tab1, tab2, tab3, tab4 = st.tabs([
            "🌟 Süper Bülten (Çifte Onay)",
            "🔥 Taktiksel & Poisson",
            "💰 Oran Hafızası",
            "📈 Oran Büyütme",
            "🏆 Endeks & Tekil Analiz"
        ])
        
        with tab_super:
            st.subheader("🌟 İki Sistemin Ortak Onayladığı Maçlar")
            st.caption("Hem **Taktiksel/Poisson Motorunun** hem de **Oran Hafızası Sisteminin (En az 15 maçlık kanıt + +6 Gol sinyalleri)** onay verdiği maçlardır.")
            super_matches = []
            if not opp_df.empty:
                for _, r in opp_df.iterrows():
                    m_name = r['Maç']
                    if m_name in odds_results:
                        o_info = odds_results[m_name]
                        taktik_norm = normalize_pred(r['Tercih'])
                        oran_norms = [normalize_pred(p) for p in o_info['saf_tahminler']]
                        
                        exact_match = taktik_norm in oran_norms
                        goal_synergy = (taktik_norm == '1.5 UST' and any(x in oran_norms for x in ['2.5 UST', '3.5 UST']))
                        
                        if exact_match or goal_synergy or o_info['arti_6']:
                            super_matches.append((r, o_info, exact_match, goal_synergy))
            if super_matches:
                for r, o_info, exact_match, goal_synergy in super_matches:
                    mac_row = o_info['mac_row']
                    tarih_goster = mac_row['Siralama_Tarihi'].strftime('%d.%m.%Y') if pd.notna(mac_row['Siralama_Tarihi']) else str(r['Tarih'])
                    saat_goster = str(mac_row.get('Time', ''))[:5] if pd.notna(mac_row.get('Time')) else ""
                    
                    with st.container(border=True):
                        if exact_match:
                            badge = f"🔥 TAM KONSENSÜS: İKİ SİSTEM DE '{r['Tercih'].upper()}' DİYOR"
                        elif goal_synergy:
                            badge = "🚀 GÜÇLÜ GOL UYUMU (TAKTİK + ORAN DESTEKLİ)"
                        else:
                            badge = "⚡ TAKTİK + SÜRPRİZ +6 GOL SİNYALİ"
                        st.markdown(f":green-background[**{badge}**]")
                        st.subheader(f"⚽ {r['Maç']} ({r['Lig']})")
                        st.caption(f"📅 **Tarih / Saat:** {tarih_goster} {saat_goster}")
                        st.markdown(f"**🔥 Taktiksel Tercih:** **{r['Tercih']}** ({r['Seri']} | Poisson xG: **{r['Poisson xG']}**)")
                        st.markdown(f"**💰 Oran Hafızası Tercihleri:** {' • '.join(o_info['etiketler']) if o_info['etiketler'] else 'Sadece +6 Gol Sinyali'}")
                        for k in o_info['kanitlar']:
                            st.text(f"📌 {k}")
                        if o_info['arti_6']:
                            st.warning(f"🚨 {o_info['arti_6'][0]}")
            else:
                st.info("Bugünkü bültende her iki sistemin onayladığı maç bulunamadı.")

        with tab1:
            if not opp_df.empty:
                st.dataframe(opp_df[['Tarih', 'Maç', 'Tercih', 'Seri', 'Poisson xG']], use_container_width=True, hide_index=True)
                st.markdown("---")
                st.subheader("📋 Seçilen Maçın Geçmiş Tablosu")
                opp_labels = [f"{r['Tarih']} | {r['Maç']} | {r['Analiz Edilen']} -> {r['Tercih']} ({r['Seri']})" for _, r in opp_df.iterrows()]
                sel_label = st.selectbox("İncelemek istediğiniz maçı seçin:", opp_labels)
                sel_row = opp_df.iloc[opp_labels.index(sel_label)]
                st.info(f"**Özet:** **{sel_row['Analiz Edilen']}**, **{sel_row['_idx']}** değeri **68+** olan rakiplere karşı oynadığı **{sel_row['_tot']} maçın {sel_row['_cnt']} tanesinde** **{sel_row['Tercih']}** sonucu aldı.")
                det_df = get_filtered_matches(all_leagues_data[sel_row['_div']], all_indices[sel_row['_div']], sel_row['_team'], sel_row['_idx'], 68, "Tümü")
                next_row = pd.DataFrame([{
                    'Date': sel_row['Tarih'], 'Match': sel_row['Maç'],
                    'Halftime': '?', 'Full time': '?', 'Result': '?', 'BTTS': '?', 'Over 2.5': '?',
                    'Opp. Index': sel_row['_opp_val'], '_total_goals': 0, '_ht_goals': -1
                }])
                det_df = pd.concat([det_df, next_row], ignore_index=True).drop(columns=['_total_goals', '_ht_goals'])
                st.dataframe(
                    det_df.style.map(style_table, subset=['Result', 'BTTS', 'Over 2.5', 'Halftime', 'Full time'])
                    .format({'Opp. Index': '{:.1f}'})
                    .background_gradient(subset=['Opp. Index'], cmap='YlGnBu'),
                    use_container_width=True, hide_index=True
                )
            else:
                st.warning("Seçili tarihlerde Poisson + %70 başarı filtresini geçen maç bulunamadı.")

        with tab2:
            c1, c2 = st.columns(2)
            with c1:
                sadece_yuzde_100 = st.toggle("🔥 Sadece %100 Tutanlar", value=False)
            with c2:
                sadece_arti_6 = st.toggle("⚽ Sadece +6 Gol Potansiyeli", value=False)
            st.divider()
            bulunan = 0
            for m_key, info in odds_results.items():
                mac = info['mac_row']
                etiketler = [t for t in info['etiketler'] if "%100" in t] if sadece_yuzde_100 else info['etiketler']
                if sadece_arti_6 and not info['arti_6']:
                    continue
                if etiketler or (not sadece_yuzde_100 and info['arti_6']):
                    bulunan += 1
                    tarih = mac['Siralama_Tarihi'].strftime('%d.%m.%Y') if pd.notna(mac['Siralama_Tarihi']) else str(mac.get('Date', ''))[:10]
                    saat = str(mac.get('Time', ''))[:5] if pd.notna(mac.get('Time')) else ""
                    lig = str(mac.get('Div', mac.get('League', '')))
                    lig_etiket = f"🏆 {lig} | " if lig and lig != 'nan' else ""
                    with st.container(border=True):
                        st.subheader(f"⚽ {m_key}")
                        st.caption(f"{lig_etiket}📅 {tarih} {saat} | 2.5 Üst: **{mac.get('B365>2.5', '-')}** | Alt: **{mac.get('B365<2.5', '-')}**")
                        etiket_md = [f":green-background[**✅ {t}**]" if "%100" in t else f":blue-background[{t}]" for t in etiketler]
                        if etiket_md:
                            st.markdown("  ".join(etiket_md))
                        if info['arti_6']:
                            st.warning(f"🔥 {info['arti_6'][0]}")
                        for k in info['kanitlar']:
                            st.text(f"📌 {k}")
            if bulunan == 0:
                st.info("Seçili filtrelere uyan oran eşleşmesi bulunamadı.")

        with tab3:
            st.header("📈 Oran Büyütme Analizi (1X ➔ MS 1 | 1.5 Üst ➔ 2.5 Üst)")
            if not opp_df.empty:
                up_rows = []
                for _, r in opp_df.iterrows():
                    tot = r['_tot']
                    if r['Tercih'] in ['1X', 'X2']:
                        target_p = 'MS 1' if r['Tercih'] == '1X' else 'MS 2'
                        w_cnt = r['_wins']
                        up_rows.append({
                            'Maç': r['Maç'], 'Ana Tahmin': f"{r['Tercih']} ({r['Seri']})",
                            'Üst Kademe': target_p, 'Üst Seri': f"{w_cnt}/{tot} (%{round((w_cnt/tot)*100)})",
                            '_up_pct': round((w_cnt/tot)*100)
                        })
                    elif r['Tercih'] == '1.5 Üst':
                        o25_cnt = r['_o25_yes']
                        up_rows.append({
                            'Maç': r['Maç'], 'Ana Tahmin': f"1.5 Üst ({r['Seri']})",
                            'Üst Kademe': '2.5 Üst', 'Üst Seri': f"{o25_cnt}/{tot} (%{round((o25_cnt/tot)*100)})",
                            '_up_pct': round((o25_cnt/tot)*100)
                        })
                if up_rows:
                    st.dataframe(pd.DataFrame(up_rows).sort_values(by='_up_pct', ascending=False).drop(columns=['_up_pct']), use_container_width=True, hide_index=True)
                else:
                    st.info("Mevcut listede 1X, X2 veya 1.5 Üst kategorisinde maç bulunmuyor.")
            else:
                st.info("Önce Taktiksel Bültende maç oluşması gerekiyor.")
        @st.cache_data(ttl=3600)
        def get_xray_summary(cache_k, lg_code, team_name, opp_name, venue_opt):
            df_p = all_leagues_data[lg_code]
            idx_d = all_indices[lg_code]
            if team_name not in idx_d.index or opp_name not in idx_d.index:
                return pd.DataFrame()
            rows = []
            for idx_cand in INDEX_COLS:
                if idx_cand not in idx_d.columns:
                    continue
                opp_val_cand = float(idx_d.loc[opp_name, idx_cand])
                if opp_val_cand >= 55:
                    dyn_th = max(55, int(opp_val_cand - 5))
                    sub_df = get_filtered_matches(df_p, idx_d, team_name, idx_cand, dyn_th, venue_opt)
                    if len(sub_df) < 3 and venue_opt != "Tümü":
                        sub_df = get_filtered_matches(df_p, idx_d, team_name, idx_cand, dyn_th, "Tümü")
                    if len(sub_df) >= 2:
                        cnt_m = len(sub_df)
                        rows.append({
                            'Endeks': idx_cand,
                            'Rakip Puanı': round(opp_val_cand, 1),
                            'Kullanılan Eşik': dyn_th,
                            'Benzer Maç': cnt_m,
                            '2.5 Üst (%)': round((sub_df['Over 2.5'] == 'Yes').mean() * 100),
                            '2.5 Alt (%)': round((sub_df['Over 2.5'] == 'No').mean() * 100),
                            'KG Var (%)': round((sub_df['BTTS'] == 'Yes').mean() * 100),
                            'MS Galibiyet (%)': round((sub_df['Result'] == 'W').mean() * 100),
                            'Yenilmezlik 1X/X2 (%)': round((sub_df['Result'] != 'L').mean() * 100)
                        })
            return pd.DataFrame(rows)

        @st.cache_data(ttl=3600)
        def auto_read_match_verdict(cache_k, lg_code, home_tm, away_tm):
            h_df = get_xray_summary(cache_k, lg_code, home_tm, away_tm, "Sadece İç Saha")
            a_df = get_xray_summary(cache_k, lg_code, away_tm, home_tm, "Sadece Deplasman")
            if h_df.empty and a_df.empty:
                return None

            def strict_weighted_avg(df, col):
                if df.empty or col not in df.columns:
                    return 0.0
                rel_df = df[df['Benzer Maç'] >= 4]
                if len(rel_df) < 2:
                    rel_df = df[df['Benzer Maç'] >= 3]
                if rel_df.empty:
                    rel_df = df
                top_df = rel_df.sort_values(by=['Rakip Puanı', 'Benzer Maç'], ascending=[False, False]).head(4)
                w = (top_df['Rakip Puanı'] / 100.0) * (top_df['Benzer Maç'] ** 2)
                return float(np.average(top_df[col], weights=w)) if w.sum() > 0 else float(top_df[col].mean())

            o25_h, o25_a = strict_weighted_avg(h_df, '2.5 Üst (%)'), strict_weighted_avg(a_df, '2.5 Üst (%)')
            u25_h, u25_a = strict_weighted_avg(h_df, '2.5 Alt (%)'), strict_weighted_avg(a_df, '2.5 Alt (%)')
            btts_h, btts_a = strict_weighted_avg(h_df, 'KG Var (%)'), strict_weighted_avg(a_df, 'KG Var (%)')
            hw_h, aw_a = strict_weighted_avg(h_df, 'MS Galibiyet (%)'), strict_weighted_avg(a_df, 'MS Galibiyet (%)')
            hunb_h, aunb_a = strict_weighted_avg(h_df, 'Yenilmezlik 1X/X2 (%)'), strict_weighted_avg(a_df, 'Yenilmezlik 1X/X2 (%)')

            o25_tot = round((o25_h * 0.50 + o25_a * 0.50) if (not h_df.empty and not a_df.empty) else max(o25_h, o25_a))
            u25_tot = round((u25_h * 0.50 + u25_a * 0.50) if (not h_df.empty and not a_df.empty) else max(u25_h, u25_a))
            btts_tot = round((btts_h * 0.50 + btts_a * 0.50) if (not h_df.empty and not a_df.empty) else max(btts_h, btts_a))

            lock_risk = False
            trap_or_form_risk = False
            home_stalled = (hw_h <= 30 and not h_df.empty)
            risk_reasons = []

            if not h_df.empty:
                lock_rows = h_df[h_df['Endeks'].str.contains('Kilit / Kısır|Mutlak Kısır')]
                trap_rows = h_df[h_df['Endeks'].str.contains('Favori Tuzağı')]
                form_rows = h_df[h_df['Endeks'].str.contains('Son 5 Maç Form')]

                if not lock_rows.empty and lock_rows.iloc[0]['Rakip Puanı'] >= 75:
                    lock_risk = True
                    o25_tot = max(20, o25_tot - 22)
                    u25_tot = min(92, u25_tot + 18)
                    risk_reasons.append(f"Rakip Kilit/Kısır Maç uzmanı (`{lock_rows.iloc[0]['Rakip Puanı']}` puan)")

                if not trap_rows.empty and trap_rows.iloc[0]['Rakip Puanı'] >= 60:
                    trap_or_form_risk = True
                    risk_reasons.append(f"Favori Tuzağı aktif (`{trap_rows.iloc[0]['Rakip Puanı']}` puan)")

                if not form_rows.empty and form_rows.iloc[0]['Rakip Puanı'] >= 68:
                    trap_or_form_risk = True
                    risk_reasons.append(f"Rakip son 5 maçta çok formda (`{form_rows.iloc[0]['Rakip Puanı']}` puan)")

            if home_stalled:
                o25_tot = max(20, o25_tot - 12)
                btts_tot = max(20, btts_tot - 10)
                risk_reasons.append(f"Ev sahibi bu tarza karşı tıkanıyor (MS 1: %{round(hw_h)})")

            max_h_sample = int(h_df['Benzer Maç'].max()) if not h_df.empty else 0
            ms1_score = round(hw_h)
            if trap_or_form_risk or max_h_sample < 4:
                ms1_score = round(ms1_score * 0.72)
            if aunb_a >= 65:
                ms1_score = max(20, ms1_score - 18)

            candidates = []
            if o25_h >= 70 and o25_a >= 70 and o25_tot >= 78 and not lock_risk:
                candidates.append(("2.5 ÜST", o25_tot))
            if btts_h >= 70 and btts_a >= 70 and btts_tot >= 78 and not lock_risk:
                candidates.append(("KG VAR", btts_tot))
            if u25_h >= 70 and u25_a >= 70 and u25_tot >= 78:
                candidates.append(("2.5 ALT", u25_tot))
            if ms1_score >= 82 and aunb_a <= 55:
                candidates.append((f"MS 1 ({home_tm})", ms1_score))
            if round(aw_a) >= 82 and hunb_h <= 55:
                candidates.append((f"MS 2 ({away_tm})", round(aw_a)))
            if round(aunb_a) >= 82 and (trap_or_form_risk or lock_risk or home_stalled):
                candidates.append((f"X2 Sürpriz ({away_tm})", round(aunb_a)))

            all_raw = [
                ("2.5 ÜST", o25_tot), ("KG VAR", btts_tot), ("2.5 ALT", u25_tot),
                (f"MS 1 ({home_tm})", ms1_score), (f"MS 2 ({away_tm})", round(aw_a))
            ]
            all_raw.sort(key=lambda x: x[1], reverse=True)
            top_raw_pick, top_raw_score = all_raw[0]

            if candidates:
                candidates.sort(key=lambda x: x[1], reverse=True)
                best_pick, best_score = candidates[0]
                second_pick, second_score = candidates[1] if len(candidates) > 1 else ("-", 0)
                is_pass = False
            else:
                best_pick = f"⛔ PAS GEÇ (Elit Eşik Altı - En Yakın: {top_raw_pick} %{top_raw_score})"
                best_score = top_raw_score
                second_pick, second_score = "-", 0
                is_pass = True
            explanation_parts = []
            if not h_df.empty:
                top_h_rows = h_df.sort_values(by=['Rakip Puanı', 'Benzer Maç'], ascending=[False, False]).head(2)
                idx_desc = [f"**{r['Endeks']}** (`{r['Rakip Puanı']}` puan)" for _, r in top_h_rows.iterrows()]
                explanation_parts.append(
                    f"Rakip **{away_tm}**, {' ve '.join(idx_desc)} özellikleriyle öne çıkıyor. "
                    f"**{home_tm}** güvenilir örneklemlerde **%{round(o25_h)} 2.5 Üst** ve **%{round(btts_h)} KG Var** üretti."
                )
            if risk_reasons:
                explanation_parts.append(f"⚠️ **Risk & Tuzak Uyarısı:** {', '.join(risk_reasons)}.")
            if not a_df.empty:
                top_a_row = a_df.sort_values(by=['Rakip Puanı', 'Benzer Maç'], ascending=[False, False]).iloc[0]
                explanation_parts.append(
                    f"Deplasman dengesinde **{away_tm}**, **{top_a_row['Endeks']}** (`{top_a_row['Rakip Puanı']}` puan) rakiplere karşı **%{round(o25_a)} 2.5 Üst** / **%{round(btts_a)} KG Var** oynuyor."
                )

            if not is_pass:
                explanation_parts.append(f"💎 **Elit Onay:** Hem ev sahibi hem deplasman verileri en az %70+ keskinlikle **{best_pick} (%{best_score})** üzerinde birleşti.")
            else:
                explanation_parts.append(f"🛡️ **Elit Filtre Koruması:** İki tarafın ayrı ayrı %70+ ve toplamda %78+ onayladığı keskin bir kesişim bulunmadığı için (Ev: %{round(o25_h)} Üst vs Dep: %{round(o25_a)} Üst) bu maç elendi.")

            return {
                'best_pick': best_pick,
                'best_score': best_score,
                'second_pick': second_pick,
                'second_score': second_score,
                'is_pass': is_pass,
                'explanation': " ".join(explanation_parts),
                'o25': o25_tot, 'u25': u25_tot, 'btts': btts_tot,
                'ms1': ms1_score, 'ms2': round(aw_a)
            }

        with tab4:
            st.subheader("🔍 Tekil Takım, Lig Analizi & Otomatik Elit Tarayıcı")
            
            valid_bulten_matches = {}
            for _, brow in fixtures_df.iterrows():
                b_div = str(brow.get('Div', '')).strip()
                bh, ba = brow['HomeTeam'], brow['AwayTeam']
                t_div = b_div if b_div in all_leagues_data else None
                if not t_div:
                    for lk, idf in all_indices.items():
                        if bh in idf.index and ba in idf.index:
                            t_div = lk
                            break
                if t_div and bh in all_indices[t_div].index and ba in all_indices[t_div].index:
                    lbl = f"[{format_lig(t_div)}] {bh} vs {ba} ({brow['Date_Str']})"
                    valid_bulten_matches[lbl] = {'div': t_div, 'home': bh, 'away': ba}

            bulten_labels = list(valid_bulten_matches.keys())
            if "t4_idx_pos" not in st.session_state:
                st.session_state["t4_idx_pos"] = 0
            if st.session_state["t4_idx_pos"] >= len(bulten_labels):
                st.session_state["t4_idx_pos"] = 0

            def apply_match_by_index(new_idx):
                if not bulten_labels:
                    return
                new_idx = max(0, min(len(bulten_labels) - 1, new_idx))
                st.session_state["t4_idx_pos"] = new_idx
                lbl = bulten_labels[new_idx]
                st.session_state["t4_radio_list"] = lbl
                m = valid_bulten_matches[lbl]
                ters = st.session_state.get("t4_swap", False)
                st.session_state["t4_lg"] = m['div']
                if not ters:
                    st.session_state["t4_tm"] = m['home']
                    st.session_state["t4_opp"] = m['away']
                    st.session_state["t4_ven"] = "Sadece İç Saha"
                else:
                    st.session_state["t4_tm"] = m['away']
                    st.session_state["t4_opp"] = m['home']
                    st.session_state["t4_ven"] = "Sadece Deplasman"

            def on_radio_change():
                lbl = st.session_state.get("t4_radio_list")
                if lbl in bulten_labels:
                    apply_match_by_index(bulten_labels.index(lbl))

            with st.expander("🚀 TEK TUŞLA TÜM BÜLTENİ TARA (Sadece Elit Karar Çıkanları Listele)", expanded=False):
                if st.button("💎 Bültendeki Tüm Elit Maçları Şimdi Bul", type="primary"):
                    elit_bulunanlar = []
                    for lbl, m in valid_bulten_matches.items():
                        v_res = auto_read_match_verdict(f"{d_key}_v24", m['div'], m['home'], m['away'])
                        if v_res and not v_res['is_pass']:
                            elit_bulunanlar.append((lbl, v_res))
                    if elit_bulunanlar:
                        st.success(f"Toplam {len(bulten_labels)} maç tarandı ve **{len(elit_bulunanlar)} adet ELİT KARAR** bulundu:")
                        for lbl, v_res in elit_bulunanlar:
                            with st.container(border=True):
                                st.markdown(f"#### ⚽ {lbl} ➔ :green-background[**💎 {v_res['best_pick']} (%{v_res['best_score']})**]")
                                if v_res['second_pick'] != "-":
                                    st.info(f"➕ **Destekleyici Elit Tercih:** {v_res['second_pick']} (%{v_res['second_score']})")
                                st.markdown(f"**2.5 Üst:** `%{v_res['o25']}` | **KG Var:** `%{v_res['btts']}` | **2.5 Alt:** `%{v_res['u25']}` | **MS 1:** `%{v_res['ms1']}` | **MS 2:** `%{v_res['ms2']}`")
                                st.caption(v_res['explanation'])
                    else:
                        st.warning("Seçili tarihlerdeki bültende Elit Barajı geçen maç bulunamadı.")

            leagues_keys = list(all_leagues_data.keys())
            if "t4_lg" not in st.session_state or st.session_state["t4_lg"] not in leagues_keys:
                st.session_state["t4_lg"] = leagues_keys[0]

            if bulten_labels:
                with st.container(border=True):
                    nav1, nav2, nav3, nav4 = st.columns([1, 1, 1.2, 1.8])
                    with nav1:
                        if st.button("⬅️ Önceki Maç", use_container_width=True, disabled=(st.session_state["t4_idx_pos"] == 0)):
                            apply_match_by_index(st.session_state["t4_idx_pos"] - 1)
                            st.rerun()
                    with nav2:
                        if st.button("Sonraki Maç ➡️", use_container_width=True, disabled=(st.session_state["t4_idx_pos"] >= len(bulten_labels) - 1)):
                            apply_match_by_index(st.session_state["t4_idx_pos"] + 1)
                            st.rerun()
                    with nav3:
                        st.toggle("🔄 Ev/Dep Ters", key="t4_swap", on_change=lambda: apply_match_by_index(st.session_state["t4_idx_pos"]))
                    with nav4:
                        st.markdown(f"📍 **Kaldığın Yer:** `{st.session_state['t4_idx_pos'] + 1} / {len(bulten_labels)}`")

                    with st.container(height=180):
                        st.radio(
                            "📋 Sabit Bülten Listesi (Seçtiğin maç işaretli kalır ve kaybolmaz):",
                            bulten_labels,
                            index=st.session_state["t4_idx_pos"],
                            key="t4_radio_list",
                            on_change=on_radio_change,
                            label_visibility="collapsed"
                        )
            with st.form("t4_fast_form"):
                r1_c1, r1_c2, r1_c3 = st.columns([1.2, 1, 1])
                with r1_c1:
                    selected_league = st.selectbox("1. Lig Seçimi", leagues_keys, format_func=format_lig, key="t4_lg")

                df_played, indices_df = all_leagues_data[selected_league], all_indices[selected_league]
                teams_list = sorted(indices_df.index.tolist())
                if "t4_tm" not in st.session_state or st.session_state["t4_tm"] not in teams_list:
                    st.session_state["t4_tm"] = teams_list[0]

                with r1_c2:
                    selected_team = st.selectbox("2. Analiz Edilecek Takım", teams_list, key="t4_tm")

                opp_options = ["Yok"] + [t for t in teams_list if t != selected_team]
                if "t4_opp" not in st.session_state or st.session_state["t4_opp"] not in opp_options:
                    st.session_state["t4_opp"] = "Yok"

                with r1_c3:
                    upcoming_opp = st.selectbox("3. Sıradaki Rakip", opp_options, key="t4_opp")

                if "t4_ven" not in st.session_state:
                    st.session_state["t4_ven"] = "Tümü"

                r2_c1, r2_c2, r2_c3, r2_c4 = st.columns([1.4, 1, 1.2, 0.8])
                with r2_c1:
                    selected_index = st.selectbox("4. Rakip Oyun Tarzı (Endeks)", INDEX_COLS, key="t4_idx")
                with r2_c2:
                    threshold = st.slider("5. Min. Rakip Eşiği", 45, 95, 65, key="t4_th")
                with r2_c3:
                    t4_venue = st.radio("6. Saha Filtresi", ["Tümü", "Sadece İç Saha", "Sadece Deplasman"], horizontal=True, key="t4_ven")
                with r2_c4:
                    st.write("")
                    st.form_submit_button("🚀 Analizi Getir", type="primary", use_container_width=True)

            if upcoming_opp != "Yok" and upcoming_opp in indices_df.index:
                verdict = auto_read_match_verdict(f"{d_key}_v24", selected_league, selected_team, upcoming_opp)
                if verdict:
                    with st.container(border=True):
                        c_net1, c_net2 = st.columns([1.8, 2.2])
                        with c_net1:
                            if verdict['is_pass']:
                                st.error(f"#### {verdict['best_pick']}")
                            else:
                                st.success(f"### 💎 ELİT KARAR: {verdict['best_pick']} (%{verdict['best_score']})")
                                if verdict['second_pick'] != "-":
                                    st.caption(f"➕ **Destekleyici Elit Tercih:** {verdict['second_pick']} (%{verdict['second_score']})")
                        with c_net2:
                            st.write("")
                            st.markdown(
                                f"**2.5 Üst:** `%{verdict['o25']}`  |  "
                                f"**KG Var:** `%{verdict['btts']}`  |  "
                                f"**2.5 Alt:** `%{verdict['u25']}`  |  "
                                f"**MS 1:** `%{verdict['ms1']}`  |  "
                                f"**MS 2:** `%{verdict['ms2']}`"
                            )
                        st.info(f"🧠 **Sistem Analiz Açıklaması:** {verdict['explanation']}")

                with st.expander("🔬 Detaylı Röntgen Tablosu (İsteğe Bağlı İnceleme)", expanded=False):
                    xray_df = get_xray_summary(f"{d_key}_v24", selected_league, selected_team, upcoming_opp, t4_venue)
                    if not xray_df.empty:
                        st.dataframe(
                            xray_df.sort_values(by=['Rakip Puanı', 'Benzer Maç'], ascending=[False, False]).head(8),
                            use_container_width=True,
                            hide_index=True
                        )

            res_df = get_filtered_matches(df_played, indices_df, selected_team, selected_index, threshold, t4_venue)
            if len(res_df) > 0:
                total_m = len(res_df)
                avg_goals = round(res_df['_total_goals'].mean(), 2)
                btts_count = (res_df['BTTS'] == 'Yes').sum()
                over25_count = (res_df['Over 2.5'] == 'Yes').sum()
                win_count = (res_df['Result'] == 'W').sum()
                draw_count = (res_df['Result'] == 'D').sum()
                loss_count = (res_df['Result'] == 'L').sum()
                ht_valid = res_df[res_df['_ht_goals'] >= 0]
                ht05_count = (ht_valid['_ht_goals'] > 0).sum()

                m1, m2, m3, m4, m5 = st.columns(5)
                m1.metric("Benzer Maç", f"{total_m} Maç", f"{win_count}G - {draw_count}B - {loss_count}M")
                m2.metric("Ort. Gol", f"{avg_goals}")
                m3.metric("2.5 Üst Oranı", f"%{round((over25_count/total_m)*100)}", f"{over25_count}/{total_m}")
                m4.metric("KG Var Oranı", f"%{round((btts_count/total_m)*100)}", f"{btts_count}/{total_m}")
                if len(ht_valid) > 0:
                    m5.metric("İY 0.5 Üst", f"%{round((ht05_count/len(ht_valid))*100)}", f"{ht05_count}/{len(ht_valid)}")

                if upcoming_opp != "Yok" and upcoming_opp in indices_df.index:
                    next_row = pd.DataFrame([{
                        'Date': 'Sıradaki Maç', 'Match': f"{selected_team} vs {upcoming_opp}",
                        'Halftime': '?', 'Full time': '?', 'Result': '?', 'BTTS': '?', 'Over 2.5': '?',
                        'Opp. Index': round(float(indices_df.loc[upcoming_opp, selected_index]), 1), '_total_goals': 0, '_ht_goals': -1
                    }])
                    res_df = pd.concat([res_df, next_row], ignore_index=True)
                st.dataframe(
                    res_df.drop(columns=['_total_goals', '_ht_goals']).style.map(style_table, subset=['Result', 'BTTS', 'Over 2.5', 'Halftime', 'Full time'])
                    .format({'Opp. Index': '{:.1f}'}).background_gradient(subset=['Opp. Index'], cmap='YlGnBu'),
                    use_container_width=True, hide_index=True
                )
            else:
                st.warning(f"Seçili kriterlerde ({selected_index} >= {threshold}, {t4_venue}) geçmiş maç bulunamadı.")

            st.divider()
            st.subheader("🏆 Arşivdeki 24 Taktiksel Endeks Performansı")
            if not bt_summary_df.empty:
                st.dataframe(bt_summary_df.sort_values(by='Başarı (%)', ascending=False), use_container_width=True, hide_index=True)

