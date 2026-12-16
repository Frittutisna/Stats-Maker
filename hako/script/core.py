import concurrent.futures, datetime, gspread, hashlib, json, logging, math, os, re, shutil, subprocess, sys, warnings, zipfile
import pandas   as pd
import numpy    as np

from .config        import *
from .dataloader    import *
from .dialog        import *
from .png           import *
from .statistics    import fetch_challonge_matches
from .web           import create_dashboard_html
from collections    import Counter, defaultdict
from pathlib        import Path
from tkinter        import messagebox

logging.getLogger("adjustText").setLevel(logging.ERROR)

warnings.filterwarnings("ignore", category  = UserWarning, module = "adjustText")
warnings.filterwarnings("ignore", message   = ".*FancyArrowPatch.*")

def _nested_int_defaultdict     (): return defaultdict(int)
def _nested_list_defaultdict    (): return defaultdict(list)

def parse_json_start_time(start_time_str, fallback_path: Path) -> float:
    if isinstance(start_time_str, str) and start_time_str.strip():
        cleaned = re.sub(r"\s*\(.*\)\s*$", "", start_time_str.strip())

        for fmt in (
            "%a %b %d %Y %H:%M:%S GMT%z",
            "%a %b %d %Y %H:%M:%S UTC%z",
            "%a %b %d %Y %H:%M:%S %z",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M:%S%z",
            "%Y-%m-%dT%H:%M:%SZ",
        ):
            try:
                dt = datetime.datetime.strptime(cleaned, fmt)
                if dt.tzinfo is None: dt = dt.replace(tzinfo = datetime.timezone.utc)
                return dt.timestamp()
            except ValueError: pass

        try:
            dt = datetime.datetime.fromisoformat(cleaned.replace("Z", "+00:00"))
            if dt.tzinfo is None: dt = dt.replace(tzinfo = datetime.timezone.utc)
            return dt.timestamp()
        except ValueError: pass

    match_fn = re.search(r"(\d{4}-\d{2}-\d{2})[_-](\d{2})-(\d{2})-(\d{2})", fallback_path.stem)

    if match_fn:
        try:
            dt = datetime.datetime.strptime(f"{match_fn.group(1)} {match_fn.group(2)}:{match_fn.group(3)}:{match_fn.group(4)}", "%Y-%m-%d %H:%M:%S").replace(tzinfo = datetime.timezone.utc)
            return dt.timestamp()
        except ValueError: pass

    try                 : return fallback_path.stat().st_mtime
    except Exception    : return 0.0

class TourAnalyzer:
    def __init__(self, tour_id: str):
        self.tour_id        = str(tour_id)
        self.script_dir     = Path(__file__).parent.parent.absolute()
        self.tour_dir       = self.script_dir / DIR_TOURS / self.tour_id
        self.browser_path   = find_browser()
        self.team_size      = 4
        self.room_size      = 8
        self.tiers          = ["1", "2", "3", "4"]

        self.s_part             = defaultdict(int)
        self.c_counts           = defaultdict(int)
        self.e_counts           = defaultdict(int)
        self.p_rev_e            = defaultdict(int)
        self.p_two_e            = defaultdict(int)
        self.p_three_or_below   = defaultdict(int)
        self.p_pts              = defaultdict(int)
        self.p_blks             = defaultdict(int)
        self.p_type_c           = defaultdict(_nested_int_defaultdict)
        self.p_type_s           = defaultdict(_nested_int_defaultdict)
        self.p_rigs             = defaultdict(int)
        self.p_rigs_h           = defaultdict(int)
        self.p_l_vint           = defaultdict(list)
        self.p_c_vint           = defaultdict(list)
        self.p_l_corr           = defaultdict(list)
        self.p_lh_vint          = defaultdict(list)
        self.p_lh_corr          = defaultdict(list)
        self.p_m_erigs          = defaultdict(int)
        self.p_l_solos          = defaultdict(int)
        self.p_hit_diff         = defaultdict(list)
        self.p_hit_vint         = defaultdict(list)
        self.p_chan_c           = defaultdict(int)
        self.p_chan_s           = defaultdict(int)
        self.p_usefulness_sum   = defaultdict(float)
        self.p_overs_sum        = defaultdict(int)
        self.p_answer_times     = defaultdict(list)
        self.p_zero_e           = defaultdict(int)
        self.p_m_solos          = defaultdict(int)
        self.p_zero_x_rigs      = defaultdict(int)
        self.p_offlist_erigs    = defaultdict(int)

        self.t_vint     = defaultdict(list)
        self.t_c_ps     = defaultdict(list)
        self.t_on_syn   = defaultdict(list)
        self.t_off_syn  = defaultdict(list)
        self.t_sh_rig   = defaultdict(list)
        self.t_solos    = defaultdict(int)
        self.t_sweeps   = defaultdict(int)

        self.genre_c            = Counter()
        self.tag_c              = Counter()
        self.global_stats       = Counter()
        self.all_diff           = []
        self.all_vint           = []
        self.song_history       = []
        self.song_data          = []
        self.chanting_ids       = set()
        self.subbed_players_set = set()
        self.sub_relations      = defaultdict(list)
        self.tour_label         = ""
        self.id_database        = {}
        self.player_acronyms    = {}
        self.main_roster_names  = set()
        self.challonge_matches  = None

        self.player_song_details    = defaultdict(_nested_list_defaultdict)
        self.tour_song_details      = defaultdict(list)
        self.team_song_details      = defaultdict(_nested_list_defaultdict)
        self.matrix_song_details    = defaultdict(list)
        self.raw_vintage_by_guess   = defaultdict(list)
        self.raw_vintage_by_list    = defaultdict(list)
        self.match_records          = []
        self.total_rounds           = 0

    def prepare_configuration(self) -> bool:
        chanting_path = self.script_dir / DIR_TOURS / FILE_CHANT

        if chanting_path.exists():
            with open(chanting_path, "r", encoding = "utf-8") as f:
                for line in f:
                    line = line.strip()
                    if line: self.chanting_ids.add(line)

        json_dir = self.tour_dir / DIR_JSONS

        if not json_dir.exists() or not any(json_dir.glob("*.json")):
            messagebox.showerror("Error", f"Folder not found or empty: {json_dir}")
            return False

        self.json_paths = list(json_dir.glob("*.json"))
        fingerprints    = defaultdict(list)

        for path in self.json_paths:
            try:
                with open(path, encoding = "utf-8") as f: data = json.load(f)
            except Exception as e:
                messagebox.showerror("JSON corrupted", f"Could not read {path.name}: {e}")
                return False

            songs = data.get("songs", [])

            if not path.stem.startswith("amq"):
                match_digits = re.search(r"(\d+)$", path.stem)

                if match_digits:
                    m = int(match_digits.group(1))

                    if m <= THRESH_SONG:
                        songs           = songs[: min(m, len(songs))]
                        data["songs"]   = songs

            if not isinstance(songs, list) or not songs:
                messagebox.showerror("Disconnected Player JSON", f"Error in {path.name}: The exporter likely disconnected; ask someone else to re-upload this JSON")
                return False

            for song in songs:
                if not isinstance(song, dict) or "videoUrl" not in song:
                    messagebox.showerror("Disconnected Player JSON", f"Error in {path.name}: The exporter likely disconnected; ask someone else to re-upload this JSON")
                    return False

            payload = json.dumps(songs, sort_keys = True, ensure_ascii = False, default = str)
            fp      = hashlib.sha256(payload.encode("utf-8")).hexdigest()

            fingerprints[fp].append(path.name)

        duplicates = [names for names in fingerprints.values() if len(names) > 1]

        if duplicates:
            msg = "\n".join([f"• {', '.join(set_files)}" for set_files in duplicates])
            messagebox.showerror("Identical JSONs", f"The following files are from the same match:\n{msg}\nDelete one")
            return False

        all_known, self.apps = scan_players(self.json_paths)
        self.player_acronyms = generate_acronyms(all_known)

        (
            self.use_teams,
            self.elo_map,
            self.assignments,
            self.t1_lookup,
            self.rosters,
            all_known,
            sub_candidates_raw,
            original_players_display,
            detected_team_size,
        ) = load_team_data(self.tour_dir, all_known, self.id_database, self.subbed_players_set, self.main_roster_names)

        self.missing_list_count = 0
        self.tour_types         = set()
        max_room_players        = 0

        for path in self.json_paths:
            with open(path, encoding = "utf-8") as f: data = json.load(f)

            songs = data.get("songs", [])
            if not songs: continue

            file_players = set()

            for song in songs:
                st = song.get("songInfo", {}).get("type")

                if st in [1, 2, 3]                  : self.tour_types.add(st)
                if not song.get("listStates", [])   : self.missing_list_count += 1

                for p in song.get("correctGuessPlayers", []):
                    if      isinstance(p, str)                  : file_players.add(p)
                    elif    isinstance(p, dict) and "name" in p : file_players.add(p["name"])

                for ls in song.get("listStates", []):
                    if isinstance(ls, dict) and "name" in ls: file_players.add(ls["name"])

            if len(file_players) > max_room_players: max_room_players = len(file_players)

        if self.use_teams   : self.team_size = detected_team_size
        else                : self.team_size = max(3, min(5, math.ceil(max_room_players / 2))) if max_room_players > 0 else 4

        self.room_size      = self.team_size * 2
        self.tiers          = [str(i) for i in range(1, self.team_size + 1)]
        total_jsons         = len(self.json_paths)
        team_count          = len(self.rosters) if self.use_teams else 0
        baseline_initial    = int(total_jsons // (team_count / 2)) if team_count > 0 else 1
        watched_valid       = self.missing_list_count <= THRESH_WTCH

        if len(self.tour_types) == 1:
            t_map           = {1: "OP", 2: "ED", 3: "IN"}
            t_str           = t_map.get(list(self.tour_types)[0], "")
            init_label      = f"Watched {t_str}" if watched_valid else f"Random {t_str}"
        else: init_label    = "Watched" if watched_valid else "Usual"

        if "Eru" in init_label and self.use_teams   : default_th = ""
        else:
            if      init_label == "Watched 2+8s"    : default_th = "25, 20, 15, 10, 5"
            elif    "Watched" in init_label         : default_th = "28, 18, 12, 6"
            else                                    : default_th = "28, 19, 8"

        meta_dialog = TourMetadataDialog(
            None,
            self.tour_id,
            init_label,
            default_th,
            baseline_initial,
            list(all_known),
            self.elo_map,
            sub_candidates_raw,
            original_players_display,
            self.tour_dir,
        )

        if meta_dialog.result is None: sys.exit(0)

        meta_res                = meta_dialog.result
        self.mode_choice        = meta_res.get("mode_choice",       "Tour")
        self.theme_choice       = meta_res.get("theme_choice",      "Light")
        self.tour_label         = meta_res["tour_label"]
        self.delta_choice       = meta_res.get("delta_choice",      "No")
        self.challonge_choice   = meta_res.get("challonge_choice",  "No")

        is_ant = (self.mode_choice == "Ant")

        stats_map = ANT_MAP_STATS               if is_ant else TOUR_MAP_STATS
        stats_key = ANT_KEY_STATS               if is_ant else TOUR_KEY_STATS
        alias_url = ANT_URL_ALIAS               if is_ant else TOUR_URL_ALIAS
        cred_name = "ant_credentials.json"      if is_ant else "credentials.json"
        auth_name = "ant_authorized_user.json"  if is_ant else "authorized_user.json"

        if self.delta_choice == "Yes" and self.tour_label in stats_map:
            print("[?] Fetching historic baselines")

            cred_file = self.script_dir / DIR_CREDS / cred_name
            auth_file = self.script_dir / DIR_CREDS / auth_name

            try:
                gc                  = gspread.oauth(credentials_filename = str(cred_file), authorized_user_filename = str(auth_file))
                sheet               = gc.open_by_key(stats_key)
                sheet_ref           = stats_map[self.tour_label]
                wks_stats           = sheet.get_worksheet_by_id(sheet_ref) if isinstance(sheet_ref, int) else sheet.worksheet(sheet_ref)
                rows_stats          = wks_stats.get_all_values()
                id_table_lookup     = load_player_ids(alias_url)
                df_stats            = pd.DataFrame(rows_stats[1:], columns = [str(c).strip() for c in rows_stats[0]])
                df_stats.columns    = [str(c).strip().lower() for c in df_stats.columns]
                history_profile_map = {}
                name_profile_map    = {}
                name_col            = next((c for c in ["player name", "name"] if c in df_stats.columns), None)

                if name_col and not df_stats.empty:
                    stat_cols = ["guess rate", "usefulness", "op guess rate", "ed guess rate", "in guess rate", "rig %", "onlist", "offlist"]

                    for col in stat_cols:
                        if col in df_stats.columns  : df_stats[col] = pd.to_numeric(df_stats[col].astype(str).str.replace("%", ""), errors = "coerce").fillna(0.0)
                        else                        : df_stats[col] = 0.0

                    if "timestamp" in df_stats.columns:
                        df_stats["timestamp"]   = pd.to_datetime(df_stats["timestamp"], errors = "coerce")
                        df_stats                = df_stats.sort_values(["timestamp"])

                    df_stats["_norm_name"]  = df_stats[name_col].str.strip().str.lower()
                    recent_df               = df_stats.groupby("_norm_name").tail(10)
                    agg_df                  = recent_df.groupby("_norm_name")[stat_cols].mean().reset_index()

                    for _, r_row in agg_df.iterrows():
                        raw_name = r_row["_norm_name"]

                        stats_data = {
                            "GR": r_row.get("guess rate",       0.0),
                            "UF": r_row.get("usefulness",       0.0),
                            "OP": r_row.get("op guess rate",    0.0),
                            "ED": r_row.get("ed guess rate",    0.0),
                            "IN": r_row.get("in guess rate",    0.0),
                            "RG": r_row.get("rig %",            0.0),
                            "ON": r_row.get("onlist",           0.0),
                            "OF": r_row.get("offlist",          0.0),
                        }

                        name_profile_map[raw_name]  = stats_data
                        pid_key                     = id_table_lookup.get(raw_name)

                        if pid_key is not None: history_profile_map[pid_key] = stats_data

                alias_txt_path      = self.tour_dir / TXT_ALIAS
                current_alias_lines = []
                seen_players        = set()

                if alias_txt_path.exists():
                    with open(alias_txt_path, "r", encoding = "utf-8") as f_alias:
                        for a_line in f_alias:
                            if "," in a_line:
                                parts       = a_line.strip().split(",")
                                p_name      = parts[0].strip()
                                alias_name  = parts[1].strip() if len(parts) > 1 else p_name

                                current_alias_lines .append ([p_name, alias_name])
                                seen_players        .add    (p_name     .lower())
                                seen_players        .add    (alias_name .lower())

                for p_name in all_known:
                    if p_name.lower() not in seen_players:
                        current_alias_lines .append     ([p_name, p_name])
                        seen_players        .add        (p_name.lower())

                with open(alias_txt_path, "w", encoding = "utf-8") as f_out:
                    for parts in current_alias_lines:
                        p_name      = parts[0].strip()
                        alias_name  = parts[1].strip()
                        p_low       = p_name.lower()
                        a_low       = alias_name.lower()
                        p_id        = id_table_lookup.get(p_low) or id_table_lookup.get(a_low)
                        h_prof      = None

                        if      p_id    in history_profile_map  : h_prof = history_profile_map[p_id]
                        elif    p_low   in name_profile_map     : h_prof = name_profile_map[p_low]
                        elif    a_low   in name_profile_map     : h_prof = name_profile_map[a_low]

                        if h_prof   : f_out.write(f"{p_name}, {alias_name}, {h_prof['GR']:.2f}, {h_prof['UF']:.2f}, {h_prof['OP']:.2f}, {h_prof['ED']:.2f}, {h_prof['IN']:.2f}, {h_prof['RG']:.2f}, {h_prof['ON']:.2f}, {h_prof['OF']:.2f}\n")
                        else        : f_out.write(f"{p_name}, {alias_name}, N/A, N/A, N/A, N/A, N/A, N/A, N/A, N/A\n")

                print("[✓] Historic baselines saved to alias.txt")
            except Exception as e:
                print(f"[!] Failed to fetch historic baselines: {e}")
                print("[!] Skipped baseline fetching")

        if "sub_results" in meta_res:
            for sub_player, replaced_player in meta_res["sub_results"].items():
                s_low                       = sub_player.lower()
                chosen_team_id, chosen_tier = self.assignments[replaced_player.lower()]
                self.assignments[s_low]     = (chosen_team_id, chosen_tier)

                self.rosters[chosen_team_id]    .add(sub_player)
                self.subbed_players_set         .add(s_low)
                self.subbed_players_set         .add(replaced_player.lower())

                self.sub_relations[replaced_player.casefold()].append(sub_player)
                self.sub_relations[s_low] = [replaced_player]

        if not self.tour_label: self.tour_label = init_label

        self.val_str        = meta_res["th_str"]
        self.base_exp       = meta_res["base_exp"]
        self.new_players    = meta_res["selected_new"]
        self.dry_choice     = meta_res.get("dry_choice",    "No")
        self.share_choice   = meta_res.get("share_choice",  "No")
        self.exp_map        = {name: (self.base_exp - 1 if name.lower() in self.subbed_players_set else self.base_exp) for name in all_known}

        return True

    def get_stage_label(self) -> str:
        team_count = len(self.rosters) if self.use_teams else 0
        if team_count == 2: return "Final" if self.base_exp >= 3 else f"R{self.base_exp}"
        return "Mid-Tour" if self.base_exp == 3  else "Final" if (team_count <= 4 and self.base_exp >= 6) or (team_count > 4 and self.base_exp >= 5) else f"R{self.base_exp}"

    def _load_and_assign_rounds(self):
        records = []

        for path in self.json_paths:
            with open(path, encoding = "utf-8") as f: data = json.load(f)
            songs = data.get("songs", [])

            if not path.stem.startswith("amq"):
                match_digits = re.search(r"(\d+)$", path.stem)

                if match_digits:
                    m = int(match_digits.group(1))
                    if m <= THRESH_SONG: songs = songs[: min(m, len(songs))]

            if not songs: continue
            raw_f_players = set()

            for s in songs:
                for p in s.get("correctGuessPlayers", []):
                    if      isinstance(p, str)                  : raw_f_players.add(p)
                    elif    isinstance(p, dict) and "name" in p : raw_f_players.add(p["name"])

                for ls in s.get("listStates", []):
                    if "name" in ls: raw_f_players.add(ls["name"])

            final_members   = set(raw_f_players)
            t_in_f          = set()

            if self.use_teams:
                t_in_f = {self.assignments[p.lower()][0] for p in raw_f_players if p.lower() in self.assignments}

                if len(t_in_f) < 2 and len(self.rosters) >= 2:
                    all_team_ids    = list(self.rosters.keys())
                    missing_teams   = [f"Team {tid} ({self.t1_lookup.get(tid, tid)})" for tid in all_team_ids if tid not in t_in_f]

                    if missing_teams:
                        dialog = AskPlayerSelectionDialog(None, f"Missing Team in {path.name}", f"Only {len(t_in_f)} team(s) detected in {path.name}, which teams are actually playing?", missing_teams)
                        if dialog.result_selection:
                            sel_tid = int(dialog.result_selection.split()[1])
                            t_in_f.add(sel_tid)

                for tid in t_in_f:
                    for m_p in self.rosters[tid]:
                        if m_p.lower() not in self.assignments:
                            for c_p in raw_f_players:
                                if c_p.lower() in self.assignments and self.assignments[c_p.lower()][0] == tid: 
                                    self.assignments[m_p.lower()] = self.assignments[c_p.lower()]

                for tid in t_in_f:
                    team_roster     = self.rosters[tid]
                    present_in_team = {p for p in raw_f_players if p.lower() in self.assignments and self.assignments[p.lower()][0] == tid}

                    if len(present_in_team) < self.team_size:
                        missing_candidates  = list(team_roster - present_in_team)
                        needed_count        = self.team_size - len(present_in_team)

                        if len(missing_candidates) > needed_count:
                            dialog = AskPlayerSelectionDialog(None, f"Ambiguous 0/0 Player in {path.name}", f"Which player is missing/playing for Team {self.t1_lookup.get(tid, tid)} in {path.name}?", sorted(missing_candidates))
                            if dialog.result_selection: final_members.add(dialog.result_selection)
                        else: final_members.update(missing_candidates)

            records.append({
                "path"          : path,
                "songs"         : songs,
                "raw_f_players" : raw_f_players,
                "final_members" : final_members,
                "t_in_f"        : t_in_f,
                "start_time_ts" : parse_json_start_time(data.get("startTime"), path),
                "round"         : 1
            })

        records.sort(key = lambda r: (r["start_time_ts"], r["path"].name))

        if self.use_teams:
            pair_groups     = defaultdict(list)
            unpaired_recs   = []

            for idx, rec in enumerate(records):
                t_ids = tuple(sorted(rec["t_in_f"]))

                if len(t_ids) == 2  : pair_groups[t_ids]    .append((idx, rec))
                else                : unpaired_recs         .append((idx, rec))

            def _is_back_to_back_pair(t_ids, items):
                if len(items) <= 1: return True

                idxs    = [i for i, _ in items]
                t_set   = set(t_ids)

                for a, b in zip(idxs, idxs[1:]):
                    for k in range(a + 1, b):
                        if records[k]["t_in_f"] & t_set: return False

                return True

            multi_pairs         = [items for items in pair_groups.values() if len(items) > 1]
            is_series_format    = len(multi_pairs) >= max(1, len(pair_groups) / 2)
            blocks              = []

            for t_ids, items in pair_groups.items():
                if len(items) > 1 and (is_series_format or _is_back_to_back_pair(t_ids, items)): blocks.append((items[0][0], t_ids, [r for _, r in items]))
                else:
                    for idx, rec in items: blocks.append((idx, t_ids, [rec]))

            for idx, rec in unpaired_recs: blocks.append((idx, tuple(sorted(rec["t_in_f"])), [rec]))

            blocks.sort(key = lambda b: b[0])
            team_used_rounds = defaultdict(set)

            for _, t_ids, recs_block in blocks:
                k = len(recs_block)

                if t_ids:
                    r = 1

                    while any((r + offset) in team_used_rounds[tid] for tid in t_ids for offset in range(k)): r += 1
                    for offset, rec in enumerate(recs_block): rec["round"] = r + offset

                    for tid in t_ids:
                        for offset in range(k): team_used_rounds[tid].add(r + offset)
                else:
                    r = max((max(s, default = 0) for s in team_used_rounds.values()), default = 0) + 1
                    for offset, rec in enumerate(recs_block): rec["round"] = r + offset

            records.sort(key = lambda r: (r["round"], r["start_time_ts"], r["path"].name))
        else:
            for idx, rec in enumerate(records): rec["round"] = idx + 1

        self.match_records  = records
        self.total_rounds   = max((r["round"] for r in records), default = 0)

    def _aggregate_records(self, records: list[dict]):
        for rec in records:
            songs           = rec["songs"]
            raw_f_players   = rec["raw_f_players"]
            final_members   = rec["final_members"]
            apply_rev       = len(final_members) % 2 == 0
            max_s           = max(s.get("songNumber", 0) for s in songs)
            f_type_totals   = defaultdict(int)

            for song in songs:
                st = song.get("songInfo", {}).get("type")
                if st in [1, 2, 3]: f_type_totals[st] += 1

            for name in final_members:
                self.s_part[name] += max_s
                for t in [1, 2, 3]: self.p_type_s[name][t] += f_type_totals[t]

            for song in songs:
                si          = song.get("songInfo",  {})
                st          = si.get("type",        3)
                t_num       = si.get("typeNumber",  0)
                ann_id      = str(si.get("annSongId"))
                is_chan     = ann_id in self.chanting_ids
                anime_name  = si.get("animeNames",  {}).get("romaji", "Unknown")
                song_name   = si.get("songName",    "Unknown")
                artist_name = si.get("artist",      "Unknown")

                if len(anime_name)  > THRESH_CHRL: anime_name   = re.sub(r"\s+\S*$", "", anime_name     [:THRESH_CHRL]) + " ..."
                if len(song_name)   > THRESH_CHRM: song_name    = re.sub(r"\s+\S*$", "", song_name      [:THRESH_CHRM]) + " ..."
                if len(artist_name) > THRESH_CHRS: artist_name  = re.sub(r"\s+\S*$", "", artist_name    [:THRESH_CHRS]) + " ..."

                type_fmt    = f"(OP{t_num})" if st == 1 else f"(ED{t_num})" if st == 2 else "(IN)"
                song_line   = f"{anime_name} {type_fmt}: {song_name} by {artist_name}"
                raw_correct = song.get("correctGuessPlayers", [])
                correct     = set()

                for p in raw_correct:
                    if      isinstance(p, str)                  : correct.add(p)
                    elif    isinstance(p, dict) and "name" in p : correct.add(p["name"])

                active_correct  = correct & final_members
                amt_correct     = len(active_correct)

                self.song_history.append((correct, raw_f_players))

                ls          = song.get("listStates", [])
                s_riggers   = {p["name"] for p in ls}

                self.global_stats["tot_c"] += len(correct)

                try:
                    vint_raw    = si.get("vintage", "")
                    yr          = int(extract_year(vint_raw)) if vint_raw else None
                    vint_scaled = float(extract_year(vint_raw)) if vint_raw else 0.0
                    vint_pretty = format_year(vint_scaled) if vint_raw else "Unknown"
                except Exception:
                    yr          = None
                    vint_pretty = "Unknown"

                if yr is not None: self.all_vint.append(yr)

                try                 : safe_diff = float(si.get("animeDifficulty", 0.0))
                except Exception    : safe_diff = 0.0

                self.all_diff   .append(safe_diff)
                self.song_data  .append({"vintage": yr if yr is not None else 0, "difficulty": safe_diff, "correct_count": int(len(correct))})

                song_line_hover = f"{anime_name} {type_fmt}: {song_name} by {artist_name} ({vint_pretty}/{safe_diff:.2f}: {len(correct)}/{self.room_size})"

                if isinstance(si.get("animeGenre"), list): self.genre_c .update(si.get("animeGenre"))
                if isinstance(si.get("animeTags"),  list): self.tag_c   .update([t for t in si.get("animeTags") if t not in EXCLUDED_TAGS])

                if yr is not None and yr > 0:
                    diffs_arr   = [s["difficulty"] for s in self.song_data]
                    max_diff_v  = max(diffs_arr) if diffs_arr else 0
                    num_x_v     = 8 if max_diff_v < 40 else 9
                    num_y_v     = 8 if max_diff_v < 40 else 9
                    x_idx_v     = min(int(math.floor(safe_diff / 5)), num_x_v - 1)
                    vint_floor = math.floor(float(yr))

                    if num_y_v == 8 : y_idx_v = 0 if vint_floor < 1995 else min(int(math.floor((vint_floor - 1995) / 5)) + 1, 7)
                    else            : y_idx_v = 0 if vint_floor < 1990 else min(int(math.floor((vint_floor - 1990) / 5)) + 1, 8)

                    self.matrix_song_details[f"{x_idx_v}-{y_idx_v}"].append(song_line_hover)

                rs      = self.room_size
                rev_cnt = rs - 1

                if len(correct) == 0: self.tour_song_details[f"Total 0/{rs}s"].append(song_line)

                elif len(correct) == 1:
                    sw_v = list(correct)[0]
                    self.tour_song_details[f"Total 1/{rs}s"].append(f"{song_line} ({sw_v})")
                    if sw_v.lower() in self.assignments: self.team_song_details[self.assignments[sw_v.lower()][0]][f"Total 1/{rs}s"].append(f"{song_line} ({sw_v})")

                elif len(correct) == 2:
                    p_list_v = list(correct)
                    self.tour_song_details[f"Total 2/{rs}s"].append(f"{song_line} ({p_list_v[0]}/{p_list_v[1]})")

                elif apply_rev and len(final_members - correct) == 1:
                    missing_player_v = list(final_members - correct)[0]
                    self.tour_song_details[f"Total {rev_cnt}/{rs}s"].append(f"{song_line} ({missing_player_v})")

                elif len(final_members - correct) == 0: self.tour_song_details[f"Total {rs}/{rs}s"].append(song_line)

                if amt_correct == 0:
                    for name in final_members: self.p_zero_e[name] += 1

                if amt_correct == 1:
                    solo_winner = list(active_correct)[0]
                    if solo_winner not in s_riggers: self.p_offlist_erigs[solo_winner] += 1

                if self.use_teams and ls:
                    t_list = list({self.assignments[p.lower()][0] for p in raw_f_players if p.lower() in self.assignments})

                    if len(t_list) == 2:
                        tA, tB = t_list[0], t_list[1]

                        cA = correct & self.rosters[tA]
                        cB = correct & self.rosters[tB]

                        for r_item in ls:
                            r_name = r_item["name"]

                            if r_name.lower() in self.assignments:
                                r_team = self.assignments[r_name.lower()][0]

                                c_my_team   = cA if r_team == tA else cB
                                c_opp_team  = cB if r_team == tA else cA

                                if len(c_my_team) == 0 and len(c_opp_team) > 0: self.p_zero_x_rigs[r_name] += 1

                for sw_v in active_correct:
                    if amt_correct == 1: self.player_song_details[sw_v][f"1/{rs}s"].append(song_line)

                    elif amt_correct == 2:
                        opp_player_v    = (list(active_correct)[1] if sw_v.casefold() == list(active_correct)[0].casefold() and len(active_correct) > 1 else list(active_correct)[0])
                        t_sw_v          = self.assignments.get(sw_v         .lower(), (None,))[0] if self.use_teams else None
                        t_opp_v         = self.assignments.get(opp_player_v .lower(), (None,))[0] if self.use_teams else None

                        if t_sw_v is not None and t_opp_v is not None and t_sw_v == t_opp_v : self.player_song_details[sw_v][f"2/{rs}s"].append(f"{song_line} (covered by {opp_player_v})")
                        else                                                                : self.player_song_details[sw_v][f"2/{rs}s"].append(f"{song_line} (blocked by {opp_player_v})")

                    if safe_diff > 0    : self.p_hit_diff[sw_v].append(safe_diff)
                    if yr is not None   : self.p_hit_vint[sw_v].append(extract_year(si.get("vintage")))

                if amt_correct <= self.team_size - 1:
                    for sw_v in active_correct: self.p_three_or_below[sw_v] += 1

                if apply_rev and len(final_members - correct) == 1:
                    missing_player_v = list(final_members - correct)[0]
                    self.player_song_details[missing_player_v][f"{rev_cnt}/{rs}s"].append(song_line)

                if isinstance(si.get("animeGenre"), list):
                    for gen in si.get("animeGenre"): self.tour_song_details[f"Genre: {gen}"].append(song_line)

                if isinstance(si.get("animeTags"), list):
                    for tag in si.get("animeTags"):
                        if tag not in EXCLUDED_TAGS: self.tour_song_details[f"Tag: {tag}"].append(song_line)

                if si.get("vintage"):
                    for p in song.get("correctGuessPlayers", []):
                        p_name_v = p if isinstance(p, str) else p.get("name") if isinstance(p, dict) else None
                        if p_name_v: self.raw_vintage_by_guess[p_name_v].append(si.get("vintage"))

                    for ls_v in song.get("listStates", []):
                        if "name" in ls_v: self.raw_vintage_by_list[ls_v["name"]].append(si.get("vintage"))

                seen_song_times = set()

                if isinstance(raw_correct, list):
                    for p in raw_correct:
                        if isinstance(p, dict) and "name" in p and "answerTime" in p:
                            try                 : seen_song_times.add((str(p["name"]).casefold(), float(p["answerTime"])))
                            except Exception    : pass

                for key_name in ["answerTimes", "answerTime", "answerTimesByPlayer", "playerAnswerTimes"]:
                    val = song.get(key_name)

                    if isinstance(val, dict):
                        for p_name, t_val in val.items():
                            try                             : seen_song_times.add((str(p_name).casefold(), float(t_val)))
                            except (ValueError, TypeError)  : pass

                name_map = {m.lower(): m for m in final_members}

                for p_name_lower, t_float in seen_song_times:
                    if p_name_lower in name_map: self.p_answer_times[name_map[p_name_lower]].append(t_float)

                if len(ls) == 1:
                    u                   =   ls[0]["name"]
                    self.p_l_solos[u]   +=  1

                    if not (len(correct) == 1 and list(correct)[0] == u): self.p_m_erigs[u] += 1

                if ls:
                    is_true_solo_rig = len(ls) == 1

                    for p in ls:
                        n_v         = p["name"]
                        marker_v    = "✓" if (n_v in active_correct) else "✗"

                        self.player_song_details[n_v]["Rigs"].append(f"{marker_v} {song_line}")

                        if is_true_solo_rig:
                            self.player_song_details[n_v]["Solo Rigs"].append(f"{marker_v} {song_line}")

                            s_v = sorted(list(active_correct - {n_v}))
                            sC_v = len(s_v)
                            tag_v = (
                                f"(0/{rs})"
                                if sC_v == 0 else f"(stolen by {s_v[0]})"
                                if sC_v == 1 else f"(stolen by {s_v[0]}/{s_v[1]})"
                                if sC_v == 2 else f"({amt_correct}/{rs})"
                            )

                            if n_v in active_correct and amt_correct == 1   : self.player_song_details[n_v]["Solo Rig Conversions"].append(f"✓ {song_line}")
                            else                                            : self.player_song_details[n_v]["Solo Rig Conversions"].append(f"✗ {song_line} {tag_v}")

                if self.use_teams:
                    t_list = list({self.assignments[p.lower()][0] for p in raw_f_players if p.lower() in self.assignments})

                    if len(t_list) == 2:
                        tA, tB = t_list[0], t_list[1]
                        cA, cB = correct & self.rosters[tA], correct & self.rosters[tB]

                        if len(cA) == self.team_size and not cB:
                            self.t_sweeps[tA]           += 1
                            self.global_stats["sweeps"] += 1

                        if len(cB) == self.team_size and not cA:
                            self.t_sweeps[tB]           += 1
                            self.global_stats["sweeps"] += 1

                        if (len(cA & final_members) == self.team_size and not (cB & final_members)) or (
                            len(cB & final_members) == self.team_size and not (cA & final_members)): 
                            self.tour_song_details[f"Total {self.team_size}-0s"].append(song_line)

                        for cur, opp in [(tA, tB), (tB, tA)]:
                            cC, oC = correct & self.rosters[cur], correct & self.rosters[opp]

                            if not oC:
                                for p in cC: self.p_pts[p] += 1

                            if len(cC) == 1 and len(oC) > 0:
                                lone_p = list(cC)[0]
                                self.p_blks[lone_p] += 1

                        for _, opp_v, cC_v, oC_v in [(tA, tB, cA & final_members, cB & final_members), (tB, tA, cB & final_members, cA & final_members)]:
                            oL_v = self.t1_lookup.get(opp_v, f"Team {opp_v}")

                            if not oC_v:
                                for p_v in cC_v: self.player_song_details[p_v]["Lives Taken"].append(f"{song_line} (from Team {oL_v})")

                            if len(cC_v) == 1 and len(oC_v) > 0:
                                oP_v = sorted(list(oC_v), key=lambda x: self.assignments.get(x.lower(), (None, str(self.team_size + 1)))[1])

                                opp_tag_v = (
                                    f"(from {oP_v[0]} in Team {oL_v})"
                                    if len(oP_v) == 1 and oP_v[0] != oL_v                       else f"(from {oP_v[0]})"
                                    if len(oP_v) == 1                                           else f"(from {oP_v[0]}/{oP_v[1]} in Team {oL_v})"
                                    if len(oP_v) == 2 and oP_v[0] != oL_v and oP_v[1] != oL_v   else f"(from {oP_v[0]}/{oP_v[1]})"
                                    if len(oP_v) == 2                                           else f"(from Team {oL_v})"
                                )

                                self.player_song_details[list(cC_v)[0]]["Lives Saved"].append(f"{song_line} {opp_tag_v}")

                    for tid in t_list:
                        ros     = self.rosters[tid]
                        c_on_t  = correct & ros

                        self.t_c_ps[tid].append(len(c_on_t) / float(self.team_size))
                        if yr is not None: self.t_vint[tid].append(yr)

                        if s_riggers & ros:
                            self.t_on_syn       [tid].append(len(c_on_t)                / float(self.team_size))
                            self.t_sh_rig       [tid].append((len(s_riggers & ros) - 1) / float(max(1, self.team_size - 1)))
                        else: self.t_off_syn    [tid].append(len(c_on_t)                / float(self.team_size))

                if len(final_members - correct) == 0: self.global_stats["fulls"] += 1

                elif apply_rev and len(final_members - correct) == 1:
                    self.global_stats["sevens"]                     += 1
                    self.p_rev_e[list(final_members - correct)[0]]  += 1

                elif len(correct) == 2:
                    self.global_stats["doubles"] += 1

                    p_list = list(correct)
                    p1, p2 = p_list[0], p_list[1]

                    self.p_two_e[p1] += 1
                    self.p_two_e[p2] += 1

                elif len(correct) == 1:
                    self.global_stats["solos"]  +=  1
                    sw                          =   list(correct)[0]
                    self.e_counts[sw]           +=  1
                    if sw.lower() in self.assignments: self.t_solos[self.assignments[sw.lower()][0]] += 1

                elif len(correct) == 0: self.global_stats["blanks"] += 1

                amtcorrect = len(correct)

                if 0 < amtcorrect <= self.room_size:
                    teamsize    = self.team_size
                    denom       = math.comb(2 * teamsize - 1, amtcorrect - 1)
                    uf_song     = sum(math.comb(2 * teamsize - (i + 2), amtcorrect - 1) / denom for i in range(teamsize)) / teamsize if denom else 0.0

                    for name in final_members:
                        if name in correct: self.p_usefulness_sum[name] += uf_song

                for name in final_members:
                    if name in correct:
                        self.c_counts       [name] += 1
                        self.p_overs_sum    [name] += len(correct)

                        if st in [1, 2, 3]:
                            self.p_type_c[name][st] += 1
                            self.player_song_details[name][f"Type {st}"].append(f"✓ {song_line}")

                        if is_chan:
                            self.p_chan_c[name] += 1
                            self.player_song_details[name]["Chant"].append(f"✓ {song_line}")

                        if yr is not None: self.p_c_vint[name]      .append(yr)
                        self.player_song_details[name]["Overall"]   .append(f"✓ {song_line}")

                    else:
                        if st in [1, 2, 3]  : self.player_song_details[name][f"Type {st}"]  .append(f"✗ {song_line}")
                        if is_chan          : self.player_song_details[name]["Chant"]       .append(f"✗ {song_line}")

                        self.player_song_details[name]["Overall"].append(f"✗ {song_line}")

                    if is_chan: self.p_chan_s[name] += 1

                if ls:
                    for p in ls:
                        n               =   p["name"]
                        self.p_rigs[n]  +=  1

                        if n in correct:
                            self.p_rigs_h[n] += 1
                            self.p_lh_corr[n].append(len(correct))
                            if yr is not None: self.p_lh_vint[n].append(yr)

                        if yr is not None: self.p_l_vint[n].append(yr)
                        self.p_l_corr[n].append(len(correct))

        if "Eru" in self.tour_label and self.use_teams:
            self.p_pts  .clear()
            self.p_blks .clear()

            for cor, raw_f_players in self.song_history:
                t_list = list({self.assignments[p.lower()][0] for p in raw_f_players if p.lower() in self.assignments})

                if len(t_list) == 2:
                    tA, tB  = t_list[0], t_list[1]
                    cA      = {self.assignments[p.lower()][1]: p for p in raw_f_players if p.lower() in self.assignments and self.assignments[p.lower()][0] == tA}
                    cB      = {self.assignments[p.lower()][1]: p for p in raw_f_players if p.lower() in self.assignments and self.assignments[p.lower()][0] == tB}

                    for tr in self.tiers:
                        pA, pB = cA.get(tr), cB.get(tr)

                        if pA and pB:
                            rA, rB = pA in cor, pB in cor

                            if rA and not rB: self.p_pts[pA] += 1
                            if rB and not rA: self.p_pts[pB] += 1

                            if rA and rB:
                                self.p_blks[pA] += 0.50
                                self.p_blks[pB] += 0.50

    def build_round_slice(self, start_round: int, end_round: int) -> "TourAnalyzer":
        sliced                      = TourAnalyzer(self.tour_id)
        sliced.script_dir           = self.script_dir
        sliced.tour_dir             = self.tour_dir
        sliced.browser_path         = self.browser_path
        sliced.team_size            = self.team_size
        sliced.room_size            = self.room_size
        sliced.tiers                = list(self.tiers)
        sliced.use_teams            = self.use_teams
        sliced.elo_map              = self.elo_map
        sliced.assignments          = self.assignments
        sliced.t1_lookup            = self.t1_lookup
        sliced.rosters              = self.rosters
        sliced.tour_label           = self.tour_label
        sliced.apps                 = getattr(self, "apps", {})
        sliced.mode_choice          = getattr(self, "mode_choice",  "Tour")
        sliced.theme_choice         = getattr(self, "theme_choice", "Light")
        sliced.val_str              = self.val_str
        sliced.base_exp             = self.base_exp
        sliced.new_players          = self.new_players
        sliced.exp_map              = self.exp_map
        sliced.main_roster_names    = self.main_roster_names
        sliced.subbed_players_set   = self.subbed_players_set
        sliced.sub_relations        = self.sub_relations
        sliced.player_acronyms      = self.player_acronyms
        sliced.chanting_ids         = self.chanting_ids
        sliced.total_rounds         = self.total_rounds
        sliced.challonge_choice     = getattr(self, "challonge_choice", "No")

        if hasattr(self, "text_var_wlt"): sliced.text_var_wlt = self.text_var_wlt

        if self.challonge_matches:
            filtered_matches = []

            for m in self.challonge_matches:
                try:
                    r_val = abs(int(m.get("round")))
                    if start_round <= r_val <= end_round: filtered_matches.append(m)
                except Exception: pass

            sliced.challonge_matches    = filtered_matches
        else: sliced.challonge_matches  = []

        sliced_records          = [r for r in self.match_records if start_round <= r["round"] <= end_round]
        sliced.match_records    = sliced_records

        sliced._aggregate_records(sliced_records)
        return sliced

    def process_and_generate(self):
        self._load_and_assign_rounds()
        self._aggregate_records(self.match_records)

        stage       = self.get_stage_label()
        mode_prefix = f"Ant {self.tour_label.strip()}" if getattr(self, "mode_choice", "Tour") == "Ant" else f"{self.tour_label.strip()} Tour"
        prefix      = f"{mode_prefix}: "

        png_path = self.tour_dir / "png"
        web_path = self.tour_dir / "site"

        for path_dir in [png_path, web_path]:
            path_dir.mkdir(parents = True, exist_ok = True)
            for item in path_dir.iterdir():
                if item.is_file(): item.unlink()

        watched_valid           = self.missing_list_count <= THRESH_WTCH
        self.challonge_matches  = fetch_challonge_matches(self) if self.use_teams else []

        tasks = [
            (create_player_png,     (self, self.elo_map, watched_valid, stage, png_path, self.apps, prefix, self.exp_map, self.base_exp, self.new_players, self.val_str)),
            (create_tour_png,       (self, self.use_teams, watched_valid, png_path)),
            (create_scatter_png,    (self, png_path, False, self.elo_map)),
            (create_song_png,       (self, png_path)),
            (create_dashboard_html, (self, web_path, self.use_teams, watched_valid)),
        ]

        if self.assignments:
            tasks.append((create_tier_png, (self, self.assignments, png_path, any(self.p_chan_s.values()))))
            if watched_valid: tasks.append((create_team_png, (self, self.assignments, self.t1_lookup, png_path)))

        if watched_valid: tasks.append((create_scatter_png, (self, png_path, True, self.elo_map)))

        with concurrent.futures.ProcessPoolExecutor() as executor:
            task_map = {executor.submit(func, *args): func.__name__ for func, args in tasks}

            for future in concurrent.futures.as_completed(task_map):
                task_name = task_map[future]

                try                     : future.result()
                except Exception as e   : print(f"Task {task_name} failed: {e}")

        png_bg_color = DARK_BG if getattr(self, "theme_choice", "Light") == "Dark" else "white"
        fuse_images(png_path, bg_color = png_bg_color)
        workspace_root = self.script_dir.parent

        target_hako_dir = workspace_root / f"hako-{self.tour_id}"
        target_hako_dir.mkdir(parents = True, exist_ok = True)

        allowed_files   = {"Player.png", "Extra.png"}
        player_file     = png_path / "Player.png"
        extra_file      = png_path / "Extra.png"

        if player_file.exists():
            shutil.copy(player_file, target_hako_dir / "Player.png")
            print(f"[✓] Copied Player.png to {target_hako_dir.name}/Player.png")

        if extra_file.exists():
            shutil.copy(extra_file, target_hako_dir / "Extra.png")
            print(f"[✓] Copied Extra.png to {target_hako_dir.name}/Extra.png")

        if web_path.exists():
            zip_dest_path = target_hako_dir / "Site.zip"

            with zipfile.ZipFile(zip_dest_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                for root_dir, _, files in os.walk(web_path):
                    for file in files:
                        file_path = os.path.join(root_dir, file)
                        arcname   = os.path.relpath(file_path, web_path)

                        zipf.write(file_path, arcname)

            print(f"[✓] Zipped site contents to {target_hako_dir.name}/Site.zip")

        for file_path in png_path.glob("*.png"):
            if file_path.name not in allowed_files:
                try                 : file_path.unlink()
                except Exception    : pass

        if      self.dry_choice     == "Yes"    and getattr(self, "mode_choice", "Tour") == "Ant"   : self._handle_ant_spreadsheet_push ()
        elif    self.dry_choice     != "No"                                                         : self._handle_dry_script_execution ()
        if      self.share_choice   == "Yes"                                                        : self._handle_github_deploy        (web_path)

    def _handle_dry_script_execution(self):
        target_jsons_dir    = self.script_dir.parent / "jsons"
        target_codes_file   = self.script_dir.parent / "codes.txt"

        source_jsons_dir    = self.tour_dir / "json"
        source_codes_file   = self.tour_dir / TXT_CODE

        script_name     = "ngm_local.py" if "ngm_local" in self.dry_choice else "ngm_stats.py"
        target_script   = self.script_dir.parent / script_name

        print(f"[?] Processing Tour {self.tour_id} using Dry's script")

        for file in self.script_dir     .glob("*.png")  : file.unlink()
        for file in target_jsons_dir    .glob("*.json") : file.unlink()

        if source_jsons_dir.exists():
            for file in source_jsons_dir.glob("*.json"): shutil.copy(file, target_jsons_dir / file.name)

        print("[✓] Copied JSONs to Dry's workspace")

        if source_codes_file.exists():
            shutil.copy(source_codes_file, target_codes_file)
            print("[✓] Copied code.txt to Dry's workspace")

        print("[?] Running Dry's script")

        try:
            subprocess.run([sys.executable, str(target_script)], cwd=str(self.script_dir.parent), check=True)
            print("[✓] Ran Dry's script successfully")

            output_dir = self.tour_dir / "dry"
            output_dir.mkdir(parents = True, exist_ok = True)

            files_to_copy = {
                "Stats.png"                         : "1-Player.png",
                "Stats2.png"                        : "2-Type.png",
                "Stats3 - Watched Exclusive.png"    : "3-List.png",
                "Stats Songs.png"                   : "4-Song.png",
                "Stats4.png"                        : "5-Extra.png",
            }

            print("[?] Copying Dry's PNGs back")

            for src_name, dest_name in files_to_copy.items():
                src_file    = self.script_dir.parent    / src_name
                dest_file   = output_dir                / dest_name

                if src_file.exists():
                    shutil.copy(src_file, dest_file)
                    print(f"[✓] Copied {src_name} as {dest_name}")
                else: print(f"[X] {src_name} not found in Dry's workspace")

        except subprocess.CalledProcessError as e: print(f"[X] Failed to run Dry's script: {e}")

    def _handle_ant_spreadsheet_push(self):
        print("[?] Pushing Ant stats to Google Spreadsheet")
        gid = ANT_MAP_STATS.get(self.tour_label, 1085890115)

        cred_file = self.script_dir / DIR_CREDS / "ant_credentials.json"
        auth_file = self.script_dir / DIR_CREDS / "ant_authorized_user.json"

        try:
            gc      = gspread.oauth(credentials_filename = str(cred_file), authorized_user_filename = str(auth_file))
            sheet   = gc.open_by_key(ANT_KEY_STATS)
            wks     = sheet.get_worksheet_by_id(gid)

            iso_timestamp   = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
            valid_elos      = [float(v) for v in self.elo_map.values() if str(v).replace(".", "", 1).isdigit() or (str(v).startswith("-") and str(v)[1:].replace(".", "", 1).isdigit())]
            avg_rank        = np.mean(valid_elos) if valid_elos else 1.0
            df_teams        = compute_team_rows(self, self.assignments, self.t1_lookup)
            team_wlt_map    = {}

            if not df_teams.empty:
                for _, t_row in df_teams.iterrows():
                    tid       = t_row["_tid"]
                    h_payload = t_row["_history"]

                    if h_payload["total_matches"] > 0:
                        w_cnt = sum(len(v) for v in h_payload["wins"]   .values())
                        l_cnt = sum(len(v) for v in h_payload["losses"] .values())
                        t_cnt = sum(len(v) for v in h_payload["ties"]   .values())

                        team_wlt_map[tid] = (w_cnt, l_cnt, t_cnt)

            def player_sort_key(x):
                gr = (self.c_counts[x] / self.s_part[x]) if self.s_part[x] else 0.0

                try                 : elo = float(self.elo_map.get(x.lower(), float("inf")))
                except Exception    : elo = float("inf")

                return (gr, -elo)

            sorted_players  = sorted(self.s_part.keys(), key = player_sort_key, reverse = True)
            rows_to_push    = [[""] * 32]

            for i, name in enumerate(sorted_players):
                tot = self.s_part[name]
                cor = self.c_counts[name]
                gr  = (cor / tot * 100) if tot else 0.0

                uf_val      = (self.p_usefulness_sum    [name] * avg_rank * self.room_size) / tot    if tot else 0.0
                erigs       = self.e_counts             [name]
                got_78      = self.p_rev_e              [name]
                avg_8       = (self.p_overs_sum         [name] / cor)                   if cor else ""
                three_below = self.p_three_or_below     [name]

                op_gr   = (self.p_type_c[name][1] / self.p_type_s[name][1] * 100) if self.p_type_s[name][1] else ""
                ed_gr   = (self.p_type_c[name][2] / self.p_type_s[name][2] * 100) if self.p_type_s[name][2] else ""
                in_gr   = (self.p_type_c[name][3] / self.p_type_s[name][3] * 100) if self.p_type_s[name][3] else ""

                avg_diff = np.mean      (self.p_hit_diff        [name]) if self.p_hit_diff      [name] else ""
                med_time = np.median    (self.p_answer_times    [name]) if self.p_answer_times  [name] else ""

                rigs            = self.p_rigs           [name]
                rigs_h          = self.p_rigs_h         [name]
                onlist          = (rigs_h / rigs * 100)                 if rigs                 else ""
                offlist         = ((cor - rigs_h) / (tot - rigs) * 100) if (tot - rigs)         else ""
                rig_pct         = (rigs / tot * 100)                    if tot                  else ""
                solo_rigs       = self.p_l_solos        [name]
                rigs_missed     = rigs - rigs_h                         if rigs                 else ""
                avg_8_rigs      = np.mean(self.p_l_corr [name])         if self.p_l_corr[name]  else ""
                zero_e          = self.p_zero_e         [name]
                lives_taken     = self.p_pts            [name]          if self.use_teams       else ""
                lives_saved     = self.p_blks           [name]          if self.use_teams       else ""
                missed_solos    = self.p_m_erigs        [name]          
                zero_x_rigs     = self.p_zero_x_rigs    [name]          if self.use_teams       else ""
                offlist_erigs   = self.p_offlist_erigs  [name]

                win_val, lose_val, tie_val = "", "", ""

                if self.use_teams and name.lower() in self.assignments:
                    tid = self.assignments[name.lower()][0]

                    if tid in team_wlt_map:
                        w_c, l_c, t_c = team_wlt_map[tid]

                        win_val  = w_c
                        lose_val = l_c
                        tie_val  = t_c

                row = [
                    iso_timestamp           if i            == 0    else "",    # Timestamp
                    name,                                                       # Name
                    round(gr,       2)      if tot                  else "",    # GR
                    round(uf_val,   2)      if uf_val               else "",    # UF
                    erigs,                                                      # 1/8
                    zero_e,                                                     # 0/8
                    got_78,                                                     # 7/8
                    round(avg_8,        2)  if avg_8        != ""   else "",    # Mean Over-8
                    three_below,                                                # <=3/8
                    round(op_gr,        2)  if op_gr        != ""   else "",    # OPGR
                    round(ed_gr,        2)  if ed_gr        != ""   else "",    # EDGR
                    round(in_gr,        2)  if in_gr        != ""   else "",    # INGR
                    lives_taken,                                                # Lives Taken
                    lives_saved,                                                # Lives Saved
                    cor,                                                        # Corrects
                    tot,                                                        # Total
                    round(avg_diff,     2)  if avg_diff     != ""   else "",    # Mean Difficulty Hit
                    round(med_time,     2)  if med_time     != ""   else "",    # Median Time
                    win_val,                                                    # Wins
                    lose_val,                                                   # Losses
                    tie_val,                                                    # Ties
                    round(onlist,       2)  if onlist       != ""   else "",    # Rig GR
                    round(offlist,      2)  if offlist      != ""   else "",    # Off GR
                    round(rig_pct,      2)  if rig_pct      != ""   else "",    # Rig Rate
                    rigs,                                                       # Rigs
                    solo_rigs,                                                  # Solo Rigs
                    missed_solos,                                               # Missed Solos
                    rigs_h                  if rigs                 else "",    # Rigs Hit
                    rigs_missed             if rigs                 else "",    # Rigs Missed
                    zero_x_rigs,                                                # Lives Lost on Rigs
                    offlist_erigs,                                              # Off 1/8
                    round(avg_8_rigs,   2)  if avg_8_rigs   != ""   else ""     # Rig Over-8
                ]

                rows_to_push.append(row)

            existing_values = wks.get_all_values()
            last_data_row   = len(existing_values)

            while last_data_row > 0 and not any(existing_values[last_data_row - 1]): last_data_row -= 1
            insert_start_row = last_data_row + 1
            wks.insert_rows(rows_to_push, row = insert_start_row, value_input_option = "USER_ENTERED")
            print("[✓] Successfully pushed Ant stats to Google Spreadsheet!")

            json_gid = ANT_MAP_STATS.get("JSON")

            try:
                wks_json        = sheet.get_worksheet_by_id(json_gid) if isinstance(json_gid, int) else sheet.worksheet("JSON")
                codes_file      = self.tour_dir / TXT_CODE
                codes_content   = ""

                if codes_file.exists():
                    with open(codes_file, "r", encoding = "utf-8") as cf: codes_content = cf.read().strip()

                export_date_str     = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
                json_rows_to_push   = []

                def safe_get(d, *keys, default = ""):
                    curr = d

                    for k in keys:
                        if not isinstance(curr, dict): return default
                        curr = curr.get(k)
                        if curr is None: return default

                    return curr

                accumulated_song_count = 0

                for file_idx, path in enumerate(self.json_paths):
                    try:
                        with open(path, "r", encoding = "utf-8") as jf: data = json.load(jf)
                    except Exception: continue

                    songs = data.get("songs", [])
                    if not isinstance(songs, list) or not songs: continue
                    accumulated_song_count += len(songs)

                    raw_match_players = set()

                    for s in songs:
                        if isinstance(s, dict):
                            for p in s.get("correctGuessPlayers", []):
                                if      isinstance(p,       str)                        : raw_match_players.add(p)
                                elif    isinstance(p,       dict) and "name" in p       : raw_match_players.add(p["name"])

                            for ls_item in s.get("listStates", []):
                                if      isinstance(ls_item, dict) and "name" in ls_item : raw_match_players.add(ls_item["name"])

                    active_players_set  = raw_match_players if raw_match_players else set(list(self.s_part.keys())[:self.room_size])
                    english_arr         = [safe_get     (s, "songInfo", "animeNames",   "english")      for s in songs]
                    romaji_arr          = [safe_get     (s, "songInfo", "animeNames",   "romaji")       for s in songs]
                    artist_arr          = [safe_get     (s, "songInfo", "artist")                       for s in songs]
                    composer_id_arr     = [str(safe_get (s, "songInfo", "composerInfo", "artistId"))    for s in songs]
                    composer_arr        = [safe_get     (s, "songInfo", "composerInfo", "name")         for s in songs]
                    arranger_id_arr     = [str(safe_get (s, "songInfo", "arrangerInfo", "artistId"))    for s in songs]
                    arranger_arr        = [safe_get     (s, "songInfo", "arrangerInfo", "name")         for s in songs]
                    song_name_arr       = [safe_get     (s, "songInfo", "songName")                     for s in songs]
                    type_arr            = [str(safe_get (s, "songInfo", "type"))                        for s in songs]
                    type_number_arr     = [str(safe_get (s, "songInfo", "typeNumber"))                  for s in songs]
                    ann_song_id_arr     = [str(safe_get (s, "songInfo", "annSongId"))                   for s in songs]
                    score_arr           = [str(safe_get (s, "songInfo", "animeScore"))                  for s in songs]
                    anime_type_arr      = [safe_get     (s, "songInfo", "animeType")                    for s in songs]
                    vintage_arr         = [safe_get     (s, "songInfo", "vintage")                      for s in songs]
                    difficulty_arr      = []

                    for s in songs:
                        diff_val = safe_get(s, "songInfo", "animeDifficulty", default = None)

                        try                             : difficulty_arr.append(f"{float(diff_val):.2f}")
                        except (ValueError, TypeError)  : difficulty_arr.append("0.00")

                    tags_arr            = [safe_get     (s, "songInfo", "animeTags",            default = [])   for s in songs]
                    genres_arr          = [safe_get     (s, "songInfo", "animeGenre",           default = [])   for s in songs]
                    alt_names_arr       = [safe_get     (s, "songInfo", "altAnimeNames",        default = [])   for s in songs]
                    alt_answers_arr     = [safe_get     (s, "songInfo", "altAnimeNamesAnswers", default = [])   for s in songs]
                    site_ann_arr        = [str(safe_get (s, "songInfo", "siteIds",              "annId"))       for s in songs]
                    site_mal_arr        = [str(safe_get (s, "songInfo", "siteIds",              "malId"))       for s in songs]
                    site_kitsu_arr      = [str(safe_get (s, "songInfo", "siteIds",              "kitsuId"))     for s in songs]
                    site_anilist_arr    = [str(safe_get (s, "songInfo", "siteIds",              "aniListId"))   for s in songs]
                    rebroadcast_arr     = [str(safe_get (s, "songInfo", "rebroadcast",          default = 0))   for s in songs]
                    dub_arr             = [str(safe_get (s, "songInfo", "dub",                  default = 0))   for s in songs]
                    season_name_arr     = [safe_get     (s, "songInfo", "seasonInfo",           "name")         for s in songs]
                    season_num_arr      = [str(safe_get (s, "songInfo", "seasonInfo",           "number"))      for s in songs]
                    pop_rank_arr        = [str(safe_get (s, "songInfo", "popularityRank"))                      for s in songs]

                    video_url_arr   = [s.get("videoUrl", "") if isinstance(s, dict) else "" for s in songs]
                    cleaned_urls    = [Path(url).name for url in video_url_arr]

                    correct_players_arr = [[
                        p if isinstance(p, str) else p.get("name", "") for p in s.get("correctGuessPlayers", [])
                        ] if isinstance(s, dict) and isinstance(s.get("correctGuessPlayers"), list)
                        else [] for s in songs
                    ]

                    answer_times_arr = [[
                        f"{float(p['answerTime']):.2f}" for p in s.get("correctGuessPlayers", [])
                            if isinstance(p, dict) and "answerTime" in p and p["answerTime"] is not None
                        ]   if isinstance(s, dict) and isinstance(s.get("correctGuessPlayers"), list)
                        else [] for s in songs
                    ]

                    incorrect_players_arr = []

                    for s in songs:
                        c_players = (
                            set(p if isinstance(p, str) else p.get("name", "") for p in s.get("correctGuessPlayers", []))
                            if isinstance(s, dict) and isinstance(s.get("correctGuessPlayers"), list) else set()
                        )

                        inc_players = sorted(list(active_players_set - c_players))
                        incorrect_players_arr.append(inc_players)

                    list_states_arr     = [s.get("listStates",      [])     if isinstance(s, dict) and isinstance(s.get("listStates"), list)                else [] for s in songs]
                    sample_point_arr    = [str(s.get("startPoint",  ""))    if isinstance(s, dict)                                                          else "" for s in songs]
                    length_arr          = [str(round(s["videoLength"]))     if isinstance(s, dict) and "videoLength" in s and s["videoLength"] is not None  else "" for s in songs]

                    json_row = [
                        # Tour
                        self.tour_label if file_idx == 0 else "",   # Tour
                        export_date_str if file_idx == 0 else "",   # Date
                        codes_content   if file_idx == 0 else "",   # Code
                        path.stem,                                  # JSON

                        # Song
                        json.dumps(romaji_arr),         # Japanese
                        json.dumps(english_arr),        # English
                        json.dumps(song_name_arr),      # Song
                        json.dumps(artist_arr),         # Artist
                        json.dumps(composer_arr),       # Composer
                        json.dumps(arranger_arr),       # Arranger
                        json.dumps(type_arr),           # Song Type
                        json.dumps(type_number_arr),    # Type Number
                        json.dumps(difficulty_arr),     # Difficulty
                        json.dumps(sample_point_arr),   # Sample
                        json.dumps(length_arr),         # Length
                        json.dumps(rebroadcast_arr),    # Rebroadcast
                        json.dumps(dub_arr),            # Dub
                        json.dumps(cleaned_urls),       # URL

                        # Anime
                        json.dumps(alt_names_arr),      # Alt Name
                        json.dumps(alt_answers_arr),    # Alt Answer
                        json.dumps(anime_type_arr),     # Anime Type
                        json.dumps(season_name_arr),    # Season
                        json.dumps(season_num_arr),     # Season Number
                        json.dumps(vintage_arr),        # Vintage
                        json.dumps(pop_rank_arr),       # Rank
                        json.dumps(score_arr),          # Score
                        json.dumps(genres_arr),         # Genre
                        json.dumps(tags_arr),           # Tag

                        # Player
                        json.dumps(correct_players_arr),    # Correct Player
                        json.dumps(answer_times_arr),       # Answer Time
                        json.dumps(incorrect_players_arr),  # Wrong Player
                        json.dumps(list_states_arr),        # List

                        # Reference
                        json.dumps(composer_id_arr),    # Composer ID
                        json.dumps(arranger_id_arr),    # Arranger ID
                        json.dumps(ann_song_id_arr),    # Song ID
                        json.dumps(site_ann_arr),       # ANN ID
                        json.dumps(site_mal_arr),       # MAL ID
                        json.dumps(site_kitsu_arr),     # Kitsu ID
                        json.dumps(site_anilist_arr),   # AniList ID
                    ]

                    json_rows_to_push.append(json_row)

                if json_rows_to_push:
                    existing_json_vals  = wks_json.get_all_values()
                    last_json_row       = len(existing_json_vals)

                    while last_json_row > 0 and not any(existing_json_vals[last_json_row - 1])  : last_json_row -= 1
                    if last_json_row > 1                                                        : json_rows_to_push.insert(0, [""] * 41)

                    insert_start_row = last_json_row + 1
                    wks_json.insert_rows(json_rows_to_push, row = insert_start_row, value_input_option = "USER_ENTERED")
                    print("[✓] Successfully pushed JSON raw data to Google Spreadsheet!")
            except Exception as e: print(f"[X] Failed to push JSON raw data to Google Spreadsheet: {e}")

        except Exception as e: print(f"[X] Failed to push Ant stats to Google Spreadsheet: {e}")

    def _handle_github_deploy(self, web_path: Path):
        timestamp   = datetime.datetime.now().strftime("%y%m%d%H%M")
        archive_dir = self.script_dir.parent / "hako" / "archive" / timestamp

        print(f"[?] Copying files to archive/{timestamp}")

        try:
            shutil.copytree(web_path, archive_dir, dirs_exist_ok=True)
            print(f"[✓] Copied all files from {web_path.name}")
        except Exception as e: print(f"[X] Failed to copy files: {e}")

        dashboard_url = f"https://frittutisna.github.io/Stats-Maker/hako/archive/{timestamp}/index.html"
        print("[?] Pushing to GitHub")

        try:
            subprocess.run(["git", "add",       "."],                   check = True)
            subprocess.run(["git", "commit",    "-m", "Updated tour"],  check = True)
            subprocess.run(["git", "push"],                             check = True)

            print(f"[✓] Deployment completed, dashboard link: {dashboard_url}")
        except subprocess.CalledProcessError as git_error: print(f"[X] Failed to push to GitHub: {git_error}")