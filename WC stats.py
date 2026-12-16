#!/usr/bin/env python
# coding: utf-8

# In[2]:


import os
import requests
import pandas as pd
from datetime import datetime
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

API_KEY = "cos.getenv("FOOTBALL_API_KEY", "YOUR_API_KEY")" 
HEADERS = {"X-Auth-Token": API_KEY}
BASE_URL = "http://api.football-data.org/v4/"
FILE_NAME = "World Cup 2026 Stats.xlsx"

# --- Ανάγνωση παλιών χειροκίνητων δεδομένων ---
saved_manual_data = {}
if os.path.exists(FILE_NAME):
    try:
        old_df = pd.read_excel(FILE_NAME, sheet_name='Matches')
        for _, row in old_df.iterrows():
            h, a = row.get("Home Team"), row.get("Away Team")
            if pd.notna(h) and pd.notna(a):
                saved_manual_data[(h, a)] = {
                    "corners": row.get("Total Corners (Manual)", ""),
                    "yellows": row.get("Total Yellows (Manual)", ""),
                    "reds": row.get("Total Reds (Manual)", "")
                }
    except Exception:
        pass

url_m = f"{BASE_URL}competitions/WC/matches?season=2026"
matches = requests.get(url_m, headers=HEADERS).json().get("matches", [])

url_s = f"{BASE_URL}competitions/WC/standings?season=2026"
standings_data = requests.get(url_s, headers=HEADERS).json().get("standings", [])

match_data = []
team_stats_dict = {}

team_to_group = {}
for m in matches:
    stage = m.get("stage")
    if stage == "GROUP_STAGE":
        grp = m.get("group")
        if grp:
            h_team = m["homeTeam"]["name"]
            a_team = m["awayTeam"]["name"]
            grp_name = str(grp).replace("_", " ").upper()
            team_to_group[h_team] = grp_name
            team_to_group[a_team] = grp_name

for m in matches:
    raw_date = m.get("utcDate", "")
    try:
        m_date = datetime.strptime(raw_date, "%Y-%m-%dT%H:%M:%SZ").strftime("%d/%m/%Y")
    except:
        m_date = raw_date

    h_team, a_team = m["homeTeam"]["name"], m["awayTeam"]["name"]
    score = m.get("score", {})
    ft, ht = score.get("fullTime", {}), score.get("halfTime", {})
    
    hg = ft.get("home") if ft.get("home") is not None else 0
    ag = ft.get("away") if ft.get("away") is not None else 0
    hg1 = ht.get("home") if ht.get("home") is not None else 0
    ag1 = ht.get("away") if ht.get("away") is not None else 0

    # Εισαγωγή παλιών δεδομένων
    old_data = saved_manual_data.get((h_team, a_team), {})
    old_c = old_data.get("corners", "")
    old_y = old_data.get("yellows", "")
    old_r = old_data.get("reds", "")

    match_data.append({
        "Date": m_date, 
        "Home Team": h_team, "Away Team": a_team,
        "Home Goals": hg, "Away Goals": ag,
        "G/G": "YES" if hg > 0 and ag > 0 else "NO",
        "Home Scored 1st Half": "YES" if hg1 > 0 else "NO",
        "Away Scored 1st Half": "YES" if ag1 > 0 else "NO",
        "Total Corners (Manual)": "" if pd.isna(old_c) else old_c, 
        "Total Yellows (Manual)": "" if pd.isna(old_y) else old_y,
        "Total Reds (Manual)": "" if pd.isna(old_r) else old_r 
    })

all_teams_table = []
for group_data in standings_data:
    if group_data.get("type") == "TOTAL":
        all_teams_table.extend(group_data.get("table", []))

grouped_standings = {}
for row in all_teams_table:
    t_name = row["team"]["name"]
    g_name = team_to_group.get(t_name, "GROUP ?")
    
    if g_name not in grouped_standings:
        grouped_standings[g_name] = []
    grouped_standings[g_name].append(row)

formatted_standings = []

for g_name in sorted(grouped_standings.keys()):
    formatted_standings.append({
        "Group": g_name, "#": "", "Team": "",
        "Played": "", "Won": "", "Draw": "", "Lost": "",
        "GF": "", "GA": "", "GD": "", "Points": "",
        "F1": "", "F2": "", "F3": "", "F4": "", "F5": "" 
    })
    
    for j, row in enumerate(grouped_standings[g_name]):
        t_name = row["team"]["name"]
        
        raw_form = str(row.get("form") or "").replace(",", "").replace(" ", "")
        form_list = [char for char in raw_form if char in ('W', 'D', 'L')]
            
        while len(form_list) < 5:
            form_list.insert(0, '?')
        form_list = form_list[-5:] 
        
        formatted_standings.append({
            "Group": "",
            "#": j + 1,
            "Team": t_name,
            "Played": row["playedGames"],
            "Won": row["won"], "Draw": row["draw"], "Lost": row["lost"],
            "GF": row["goalsFor"], "GA": row["goalsAgainst"], "GD": row["goalDifference"],
            "Points": row["points"],
            "F1": form_list[0], "F2": form_list[1], 
            "F3": form_list[2], "F4": form_list[3], "F5": form_list[4]
        })
        
        if t_name not in team_stats_dict:
            team_stats_dict[t_name] = {
                "Team": t_name, 
                "Goals For": row["goalsFor"], 
                "Goals Against": row["goalsAgainst"]
            }
            
    formatted_standings.append({col: "" for col in formatted_standings[-1].keys()})

df_matches = pd.DataFrame(match_data)
df_teams = pd.DataFrame(list(team_stats_dict.values())).sort_values(by="Team")
df_standings_final = pd.DataFrame(formatted_standings)

with pd.ExcelWriter(FILE_NAME, engine='openpyxl') as writer:
    df_matches.to_excel(writer, sheet_name='Matches', index=False)
    df_teams.to_excel(writer, sheet_name='Team Stats', index=False)
    df_standings_final.to_excel(writer, sheet_name='Standings', index=False)
    
    wb = writer.book
    
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    header_green = PatternFill(start_color="A9DFBF", end_color="A9DFBF", fill_type="solid")
    
    win_f = PatternFill(start_color="4CAF50", end_color="4CAF50", fill_type="solid") 
    draw_f = PatternFill(start_color="FFC107", end_color="FFC107", fill_type="solid") 
    lose_f = PatternFill(start_color="F44336", end_color="F44336", fill_type="solid") 
    unk_f = PatternFill(start_color="9E9E9E", end_color="9E9E9E", fill_type="solid") 
    
    white_font = Font(color="FFFFFF", bold=True)
    black_font = Font(color="000000", bold=True)
    center_align = Alignment(horizontal="center", vertical="center")
    
    ws_m = wb['Matches']
    cols_m = {col.value: idx for idx, col in enumerate(ws_m[1], start=1)}
    for r in range(2, ws_m.max_row + 1):
        if 'G/G' in cols_m and ws_m.cell(r, cols_m['G/G']).value == "YES":
            ws_m.cell(r, cols_m['G/G']).fill = green_fill
        for c in ['Home Scored 1st Half', 'Away Scored 1st Half']:
            if c in cols_m and ws_m.cell(r, cols_m[c]).value == "YES":
                ws_m.cell(r, cols_m[c]).fill = green_fill
                
    if 'Total Corners (Manual)' in cols_m:
        let = get_column_letter(cols_m['Total Corners (Manual)'])
        ws_m.conditional_formatting.add(f'{let}2:{let}150', CellIsRule(operator='>=', formula=['7'], fill=green_fill))
    if 'Total Yellows (Manual)' in cols_m:
        let = get_column_letter(cols_m['Total Yellows (Manual)'])
        ws_m.conditional_formatting.add(f'{let}2:{let}150', CellIsRule(operator='>=', formula=['3'], fill=green_fill))
    if 'Total Reds (Manual)' in cols_m:
        let = get_column_letter(cols_m['Total Reds (Manual)'])
        ws_m.conditional_formatting.add(f'{let}2:{let}150', CellIsRule(operator='>=', formula=['1'], fill=red_fill))

    ws_s = wb['Standings']
    cols_s = {col.value: idx for idx, col in enumerate(ws_s[1], start=1)}
    
    for r in range(2, ws_s.max_row + 1):
        cell_val = ws_s.cell(r, 1).value
        if cell_val and "GROUP" in str(cell_val).upper():
            for c in range(1, ws_s.max_column + 1):
                ws_s.cell(r, c).fill = header_green
                ws_s.cell(r, c).font = black_font
                
        for f_col in ['F1', 'F2', 'F3', 'F4', 'F5']:
            if f_col in cols_s:
                c_idx = cols_s[f_col]
                f_cell = ws_s.cell(r, c_idx)
                f_val = f_cell.value
                
                if f_val == 'W':
                    f_cell.fill, f_cell.font, f_cell.alignment = win_f, white_font, center_align
                elif f_val == 'D':
                    f_cell.fill, f_cell.font, f_cell.alignment = draw_f, black_font, center_align
                elif f_val == 'L':
                    f_cell.fill, f_cell.font, f_cell.alignment = lose_f, white_font, center_align
                elif f_val == '?':
                    f_cell.fill, f_cell.font, f_cell.alignment = unk_f, white_font, center_align

    for ws in wb.worksheets:
        for col in ws.columns:
            col_letter = col[0].column_letter
            if ws.title == 'Standings' and col[0].value in ['F1', 'F2', 'F3', 'F4', 'F5']:
                ws.column_dimensions[col_letter].width = 4 
            else:
                ws.column_dimensions[col_letter].width = max((len(str(c.value)) for c in col if c.value), default=0) + 4

print(f"Το αρχείο {FILE_NAME} ενημερώθηκε επιτυχώς!")

import smtplib
import os
from email.message import EmailMessage

msg = EmailMessage()
msg['Subject'] = 'Στατιστικά Μουντιάλ'
msg['From'] = os.environ['EMAIL_USER']
msg['To'] = os.environ['EMAIL_RECEIVER']
msg.set_content('Το σημερινό αρχείο στατιστικών.')

# Άλλαξε το 'stats.xlsx' με το όνομα του δικού σου αρχείου
with open('stats.xlsx', 'rb') as f:
    msg.add_attachment(f.read(), maintype='application', subtype='octet-stream', filename='stats.xlsx')

with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
    smtp.login(os.environ['EMAIL_USER'], os.environ['EMAIL_PASS'])
    smtp.send_message(msg)
# In[ ]:




