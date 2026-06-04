import requests
import pandas as pd
from datetime import datetime
import os
import time
from openpyxl.styles import PatternFill

# 1. Settings
API_KEY = "8bdb8d0dac8cfb60ca5ccea6b8b58f16"
HEADERS = {"x-apisports-key": API_KEY}
BASE_URL = "https://v3.football.api-sports.io/"
FILE_NAME = "WC_2026_Betting_Stats.xlsx"

from datetime import datetime, timedelta # Χρειαζόμαστε το timedelta για να κάνουμε αφαίρεση ημερών

# Βρίσκουμε την ημερομηνία μείον 1 ημέρα (χθες)
yesterday = datetime.today() - timedelta(days=1)
today_date = yesterday.strftime('%Y-%m-%d')


def get_api_data(endpoint, params):
    response = requests.get(BASE_URL + endpoint, headers=HEADERS, params=params)
    return response.json().get("response", [])

print(f"--- Starting match search for: {today_date} ---")
fixtures = get_api_data("fixtures", {"date": today_date}) 

if not fixtures:
    print("No matches found for today.")
else:
    print(f"Found {len(fixtures)} matches in total! Starting stats download...")
    match_data_list = []
    player_data_list = []

    for index, f in enumerate(fixtures, start=1):
        m_id = f["fixture"]["id"]
        h_team = f["teams"]["home"]["name"]
        a_team = f["teams"]["away"]["name"]
        
        print(f"[{index}/{len(fixtures)}] Loading: {h_team} vs {a_team}...")
        
        # Goals and Halves
        h_goals = f["goals"]["home"] if f["goals"]["home"] is not None else 0
        a_goals = f["goals"]["away"] if f["goals"]["away"] is not None else 0
        h_goals_1st = f["score"]["halftime"]["home"] if f["score"]["halftime"]["home"] is not None else 0
        a_goals_1st = f["score"]["halftime"]["away"] if f["score"]["halftime"]["away"] is not None else 0
        
        h_goals_2nd = h_goals - h_goals_1st
        a_goals_2nd = a_goals - a_goals_1st
        
        gg = "YES" if h_goals > 0 and a_goals > 0 else "NO"
        h_scored_1st = "YES" if h_goals_1st > 0 else "NO"
        h_scored_2nd = "YES" if h_goals_2nd > 0 else "NO"
        a_scored_1st = "YES" if a_goals_1st > 0 else "NO"
        a_scored_2nd = "YES" if a_goals_2nd > 0 else "NO"

        # Team Stats
        team_stats = get_api_data("fixtures/statistics", {"fixture": m_id})
        h_corners, a_corners, h_yellow, a_yellow, h_red, a_red = 0, 0, 0, 0, 0, 0
        
        if len(team_stats) == 2:
            for t in team_stats:
                t_name = t["team"]["name"]
                stats_dict = {s["type"]: s["value"] for s in t["statistics"] if s["value"] is not None}
                
                if t_name == h_team:
                    h_corners = stats_dict.get("Corner Kicks", 0)
                    h_yellow = stats_dict.get("Yellow Cards", 0)
                    h_red = stats_dict.get("Red Cards", 0)
                else:
                    a_corners = stats_dict.get("Corner Kicks", 0)
                    a_yellow = stats_dict.get("Yellow Cards", 0)
                    a_red = stats_dict.get("Red Cards", 0)

        match_data_list.append({
            "Date": today_date, "Home Team": h_team, "Away Team": a_team,
            "Home Goals": h_goals, "Away Goals": a_goals, "G/G": gg,
            "Home Scored 1st Half": h_scored_1st, "Home Scored 2nd Half": h_scored_2nd,
            "Away Scored 1st Half": a_scored_1st, "Away Scored 2nd Half": a_scored_2nd,
            "Home Corners": h_corners, "Away Corners": a_corners,
            "Home Cards (Y/R)": f"{h_yellow}/{h_red}", "Away Cards (Y/R)": f"{a_yellow}/{a_red}"
        })

        # Player Stats
        player_stats = get_api_data("fixtures/players", {"fixture": m_id})
        for team_p in player_stats:
            p_team_name = team_p["team"]["name"]
            for p in team_p["players"]:
                p_name = p["player"]["name"]
                p_pos = p["player"]["position"]
                
                stats = p["statistics"][0] if p["statistics"] else {}
                p_shots_tot = stats.get("shots", {}).get("total") or 0
                p_shots_on = stats.get("shots", {}).get("on") or 0
                p_shots_off = p_shots_tot - p_shots_on
                p_saves = stats.get("goals", {}).get("saves") or 0
                p_yellow = stats.get("cards", {}).get("yellow") or 0
                p_red = stats.get("cards", {}).get("red") or 0

                player_data_list.append({
                    "Date": today_date, "Player": p_name, "Team": p_team_name, "Position": p_pos,
                    "Saves": p_saves, "Shots on Target": p_shots_on, "Shots off Target": p_shots_off,
                    "Yellow Cards": p_yellow, "Red Cards": p_red
                })
        
        # Small delay to prevent API rate limiting
        time.sleep(0.5)

    print("--- Download complete! Preparing Excel... ---")
    
    df_new_matches = pd.DataFrame(match_data_list)
    df_new_players = pd.DataFrame(player_data_list)
    
    if df_new_players.empty:
        df_new_players = pd.DataFrame(columns=[
            "Date", "Player", "Team", "Position", "Saves", 
            "Shots on Target", "Shots off Target", "Yellow Cards", "Red Cards"
        ])

    df_combined_matches = df_new_matches
    df_combined_players = df_new_players

    # Load Old Data & Append
    if os.path.exists(FILE_NAME):
        try:
            df_old_matches = pd.read_excel(FILE_NAME, sheet_name='Matches')
            df_combined_matches = pd.concat([df_old_matches, df_new_matches], ignore_index=True)
        except: pass
        try:
            df_old_players = pd.read_excel(FILE_NAME, sheet_name='Players')
            df_old_players = df_old_players[df_old_players['Position'].notna() & (df_old_players['Position'] != "")]
            df_combined_players = pd.concat([df_old_players, df_new_players], ignore_index=True)
        except: pass

    # Format Players (Group by Team)
    if not df_combined_players.empty:
        df_combined_players = df_combined_players.sort_values(by=['Team', 'Player'])
        
        formatted_players = []
        for team, group in df_combined_players.groupby('Team'):
            team_row = {col: "" for col in df_combined_players.columns}
            team_row['Player'] = f"📍 {team.upper()}"
            formatted_players.append(team_row)
            
            for _, row in group.iterrows():
                formatted_players.append(row.to_dict())
                
            empty_row = {col: "" for col in df_combined_players.columns}
            formatted_players.append(empty_row)
            
        df_final_players = pd.DataFrame(formatted_players)
    else:
        df_final_players = df_combined_players 

    # Calculate AVG Goals
    if not df_combined_matches.empty:
        df_home = df_combined_matches[['Home Team', 'Home Goals']].rename(columns={'Home Team': 'Team', 'Home Goals': 'Goals'})
        df_away = df_combined_matches[['Away Team', 'Away Goals']].rename(columns={'Away Team': 'Team', 'Away Goals': 'Goals'})
        df_avg_goals = pd.concat([df_home, df_away]).groupby('Team')['Goals'].mean().reset_index().rename(columns={'Goals': 'AVG Goals'})
    else:
        df_avg_goals = pd.DataFrame(columns=['Team', 'AVG Goals'])

    # Write to Excel
    print("--- Saving and applying formatting to Excel... ---")
    with pd.ExcelWriter(FILE_NAME, engine='openpyxl') as writer:
        df_combined_matches.to_excel(writer, sheet_name='Matches', index=False)
        df_final_players.to_excel(writer, sheet_name='Players', index=False)
        df_avg_goals.to_excel(writer, sheet_name='Team AVG', index=False)
        
        workbook = writer.book
        
        # Auto-adjust column width
        for sheet in workbook.sheetnames:
            ws = workbook[sheet]
            for col in ws.columns:
                max_len = 0
                col_letter = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_len:
                            max_len = len(str(cell.value))
                    except: pass
                ws.column_dimensions[col_letter].width = max_len + 2
                
        # Color "Shots on Target" > 1
        ws_players = workbook['Players']
        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        
        target_col = None
        for idx, col_name in enumerate(df_final_players.columns, start=1):
            if col_name == "Shots on Target":
                target_col = idx
                break
                
        if target_col and not df_final_players.empty:
            for row in range(2, ws_players.max_row + 1):
                cell = ws_players.cell(row=row, column=target_col)
                if isinstance(cell.value, (int, float)) and cell.value > 1:
                    cell.fill = green_fill

    print(f"--- SUCCESS! File {FILE_NAME} is ready! ---")
