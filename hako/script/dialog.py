import io, json, os, re, sys, urllib.request, zipfile
import tkinter as tk

from .config import *
from pathlib import Path
from tkinter import messagebox, ttk

def get_local_version():
    try:
        script_dir  = Path(__file__).parent.parent.parent.absolute()
        readme_path = script_dir / "README.md"

        if readme_path.exists():
            content = readme_path.read_text(encoding = "utf-8", errors = "ignore")
            match   = re.search(r'v?(\d+\.\d+(?:\.\d+)*)', content)

            if match: return match.group(1)
    except Exception as e: print(f"[!] Failed to read local version from README.md: {e}")

    return "0.0.0"

def parse_version(v_str):
    cleaned = v_str.lstrip('v').strip()
    parts   = []

    for p in cleaned.split('.'):
        try                 : parts.append(int(p))
        except ValueError   : parts.append(0)

    return tuple(parts)

def check_github():
    try:
        url = "https://api.github.com/repos/Frittutisna/Stats-Maker/releases/latest"
        req = urllib.request.Request(url, headers = {"User-Agent": "Stats-Maker-Updater"})

        with urllib.request.urlopen(req, timeout = 3) as response:
            data        = json.loads(response.read().decode())
            tag_name    = data.get("tag_name", "")

        local_v = get_local_version()

        if tag_name:
            remote_tuple    = parse_version(tag_name)
            local_tuple     = parse_version(local_v)

            if remote_tuple > local_tuple: return True, tag_name
    except Exception as e: print(f"[!] Failed to check GitHub releases: {e}")

    return False, None

def update(tour_dialog_window, tag_name):
    try:
        print(f"[?] Downloading {tag_name} from GitHub")

        zip_url = f"https://github.com/Frittutisna/Stats-Maker/archive/refs/tags/{tag_name}.zip"
        req     = urllib.request.Request(zip_url, headers={"User-Agent": "Stats-Maker-Updater"})

        with urllib.request.urlopen(req) as response: zip_data = response.read()
        project_root = Path(__file__).parent.parent.parent.absolute()

        with zipfile.ZipFile(io.BytesIO(zip_data)) as zf:
            for member in zf.namelist():
                parts = Path(member).parts

                if len(parts) > 1:
                    target_path = project_root / Path(*parts[1:])

                    if member.endswith('/'): target_path.mkdir(parents = True, exist_ok = True)
                    else:
                        target_path.parent.mkdir(parents = True, exist_ok = True)
                        with zf.open(member) as source, open(target_path, "wb") as target: target.write(source.read())

        print("[✓] Update complete, restarting hako_stats.py")

        tour_dialog_window.destroy()
        os.execv(sys.executable, [sys.executable] + sys.argv)

    except Exception as e: messagebox.showerror("Update Failed", f"Could not complete update: {e}")

class CustomSpinbox(tk.Frame):
    def __init__(self, parent, from_, to, initial_val = 1, state = "normal"):
        super().__init__(parent, bg = "white")

        self.from_  = from_
        self.to     = to
        self._state = state
        self.var    = tk.StringVar(value = str(initial_val))
        vcmd        = (self.register(self._validate_input), '%P')
        btn_width   = 25
        btn_height  = 25

        self.btn_dec = tk.Canvas(self, width = btn_width, height = btn_height, bg = "black", highlightthickness = 0, borderwidth = 0, cursor = "hand2")
        self.btn_dec.create_polygon(7, 9, 17, 9, 12, 15, fill = "white")
        self.btn_dec.grid(row = 0, column = 0, sticky = "nsew")
        self.btn_dec.bind("<Button-1>", lambda _: self._adjust_value(-1))

        self.entry = tk.Entry(
            self, 
            textvariable        = self.var, 
            bg                  = "white", 
            fg                  = "black", 
            font                = ("Segoe UI", 10), 
            justify             = "center", 
            width               = 4,
            bd                  = 1, 
            relief              = "solid", 
            highlightthickness  = 0, 
            validate            = "key", 
            validatecommand     = vcmd
        )

        self.entry.grid(row = 0, column = 1, sticky = "ns")
        self.grid_columnconfigure(1, minsize = btn_width)

        self.btn_inc = tk.Canvas(self, width = btn_width, height = btn_height, bg = "black", highlightthickness = 0, borderwidth = 0, cursor = "hand2")
        self.btn_inc.create_polygon(12, 9, 7, 15, 17, 15, fill = "white")
        self.btn_inc.grid(row = 0, column = 2, sticky = "nsew")
        self.btn_inc.bind("<Button-1>", lambda _: self._adjust_value(1))

        if state == "disabled": self.configure_state("disabled")

    def _validate_input(self, current_text):
        if current_text == ""       : return True
        if current_text.isdigit()   : return self.from_ <= int(current_text) <= self.to

        return False

    def _adjust_value(self, delta):
        if self._state == "disabled": return

        try                 : curr = int(self.var.get())
        except ValueError   : curr = self.from_

        new_val = max(self.from_, min(self.to, curr + delta))
        self.var.set(str(new_val))

    def get(self):
        try                 : return int(self.var.get())
        except ValueError   : return self.from_

    def set(self, val): self.var.set(str(max(self.from_, min(self.to, int(val)))))

    def configure_state(self, state):
        self._state = state

        if state == "disabled":
            self.entry      .configure  (state = "disabled", disabledbackground = "gray75", disabledforeground = "gray50")
            self.btn_dec    .configure  (bg = "gray75", cursor = "")
            self.btn_inc    .configure  (bg = "gray75", cursor = "")
            self.btn_dec    .itemconfig (1, fill = "gray50")
            self.btn_inc    .itemconfig (1, fill = "gray50")

        else:
            self.entry      .configure(state="normal")
            self.btn_dec    .configure(bg = "black", cursor = "hand2")
            self.btn_inc    .configure(bg = "black", cursor = "hand2")
            self.btn_dec    .itemconfig(1, fill = "white")
            self.btn_inc    .itemconfig(1, fill = "white")

class UnifiedDialog(tk.Toplevel):
    def __init__(self, parent, title, prompt, update_available = False, update_tag = None):
        super().__init__(parent)

        self.title(title)
        self.result = None

        if parent is not None   : self.geometry(f"+{parent.winfo_rootx() + 50}+{parent.winfo_rooty() + 50}")
        else                    : self.geometry("+100+100")

        main_frame = ttk.Frame(self, padding = 8)
        main_frame.pack(fill = tk.BOTH)

        if prompt: ttk.Label(main_frame, text = prompt, font = ("Segoe UI", 10)).pack(anchor = "w")

        self.container = ttk.Frame(main_frame)
        self.container.pack(fill = tk.BOTH)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill = tk.X)

        if update_available : self.confirm_btn = ttk.Button(btn_frame, text = "Update",     command = lambda: update(self, update_tag))
        else                : self.confirm_btn = ttk.Button(btn_frame, text = "Confirm",    command = self.on_confirm)

        self.confirm_btn.pack(side = tk.RIGHT)
        self.bind("<Return>", lambda _: self.on_confirm() if not update_available else update(self, update_tag))

    def on_confirm(self): self.destroy()

class TourSelectionDialog(UnifiedDialog):
    def __init__(self, parent, tour_ids):
        super().__init__(parent, "Tour Selection", "Which tours should be processed?")

        self.selected_tours = []
        self.vars           = {}
        self.fill_color     = "#000000"

        script_dir  = Path(__file__).parent.parent.absolute()
        states      = {}

        for tid in tour_ids:
            t_path          = script_dir / DIR_TOURS / str(tid)
            json_dir        = t_path / DIR_JSONS
            is_recommended  = False

            if json_dir.exists() and len(list(json_dir.glob("*.json"))) > 1: is_recommended = True
            states[tid] = is_recommended

        active_tours = [tid for tid, is_rec in states.items() if is_rec]

        if len(active_tours) == 1:
            self.selected_tours = active_tours
            self.destroy()
            return

        for tid in tour_ids:
            is_active       = states[tid]
            var             = tk.BooleanVar(value = is_active)
            self.vars[tid]  = var
            item_frame      = ttk.Frame(self.container)

            item_frame.pack(anchor = "w")
            
            if is_active:
                initial_bg = self.fill_color
                lbl_state  = "normal"

            else:
                initial_bg = "gray75"
                lbl_state  = "disabled"

            box = tk.Canvas(item_frame, width = 10, height = 10, bg = initial_bg, highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))

            lbl = ttk.Label(item_frame, text = f"Tour {tid}", font = ("Segoe UI", 10), state = lbl_state)
            lbl.pack(side = tk.LEFT)

            for widget in (box, lbl): widget.bind("<Button-1>", lambda _, t = tid, b = box, l = lbl, a = is_active: self.toggle_custom(t, b, l, a))

        self.protocol       ("WM_DELETE_WINDOW", lambda: [setattr(self, 'selected_tours', []), self.destroy()])
        self.grab_set       ()
        self.wait_window    ()

    def toggle_custom(self, tid, box, lbl, is_recommended_tour):
        new_val = not self.vars[tid].get()
        self.vars[tid].set(new_val)
        
        if new_val:
            box.configure(bg    = self.fill_color)
            lbl.configure(state = "normal")
        else:
            if is_recommended_tour:
                box.configure(bg    = "white")
                lbl.configure(state = "normal")

            else:
                box.configure(bg    = "gray75")
                lbl.configure(state = "disabled")

    def on_confirm(self):
        self.selected_tours = [tid for tid, var in self.vars.items() if var.get()]
        super().on_confirm()

class TourMetadataDialog(UnifiedDialog):
    def __init__(self, parent, tour_id, init_label, default_th, baseline_initial, active_players, elo_map = None, sub_candidates = None, original_players_list = None, tour_dir = None):
        has_update, update_tag  = check_github      ()
        version                 = get_local_version ()

        super().__init__(parent, f"Tour {tour_id} Configuration v{version}", "", update_available = has_update, update_tag = update_tag)
        self.fill_color = "#000000"

        script_dir          = Path(__file__).parent.parent.absolute()
        ant_cred_path       = script_dir / DIR_CREDS / "ant_credentials.json"
        self.has_ant_creds  = ant_cred_path.exists()
        self.tour_dir       = tour_dir
        saved_mode          = None
        saved_theme         = None

        if self.tour_dir and (self.tour_dir / TXT_CONFIG).exists():
            try:
                with open(self.tour_dir / TXT_CONFIG, "r", encoding = "utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if not line: continue

                        sep = "=" if "=" in line else ":" if ":" in line else None
                        if not sep: continue

                        key, val    = [part.strip() for part in line.split(sep, 1)]
                        key_low     = key.lower()

                        if      key_low == "mode"   : saved_mode    = val
                        elif    key_low == "theme"  : saved_theme   = val
            except Exception: pass

        initial_mode    = saved_mode    if saved_mode   in ["Tour", "Ant"]      else ("Ant" if self.has_ant_creds else "Tour")
        initial_theme   = saved_theme   if saved_theme  in ["Light", "Dark"]    else "Light"
        self.mode_var   = tk.StringVar(value = initial_mode)
        self.theme_var  = tk.StringVar(value = initial_theme)

        left_frame   = ttk.Frame(self.container)
        mid_frame    = ttk.Frame(self.container)
        right_frame  = ttk.Frame(self.container)

        left_frame                                                                  .pack(side = tk.LEFT, fill = tk.BOTH, expand = True, padx = 10)
        if not (self.has_ant_creds and self.mode_var.get() == "Ant"):  mid_frame    .pack(side = tk.LEFT, fill = tk.BOTH, expand = True, padx = 10)
        right_frame                                                                 .pack(side = tk.LEFT, fill = tk.BOTH, expand = True, padx = 10)

        f_mode_container = ttk.Frame(left_frame)
        f_mode_container.pack(anchor = "w", pady = (0, 8))

        if self.has_ant_creds:
            lbl_tour = ttk.Label(f_mode_container, text = "Tour", font = ("Segoe UI", 10, "bold"))
            lbl_tour.pack(side = tk.LEFT, padx = (0, 5))

            self.toggle_canvas = tk.Canvas(f_mode_container, width = 40, height = 20, highlightthickness = 0)
            self.toggle_canvas.pack(side = tk.LEFT)

            lbl_ant = ttk.Label(f_mode_container, text = "Ant", font = ("Segoe UI", 10, "bold"))
            lbl_ant.pack(side = tk.LEFT, padx = (5, 16))

            def toggle_mode(_ = None):
                new_mode = "Ant" if self.mode_var.get() == "Tour" else "Tour"
                self.mode_var.set(new_mode)

                if new_mode == "Ant":
                    mid_frame.pack_forget()
                    self._select_np_opt("No")
                    for name, var in self.player_vars.items(): var.set(False)

                else:
                    mid_frame.pack(side = tk.LEFT, fill = tk.BOTH, expand = True, padx = 10, before = right_frame)
                    has_round_elo, round_elo_players = self._check_round_elos()

                    if has_round_elo:
                        self._select_np_opt("Yes")
                        for name, var in self.player_vars.items(): var.set(name.lower() in round_elo_players)

                    else:
                        self._select_np_opt("No")
                        for name, var in self.player_vars.items(): var.set(False)

                self._update_np_state   ()
                self._draw_toggle       ()

            self.toggle_canvas  .bind("<Button-1>", toggle_mode)
            lbl_tour            .bind("<Button-1>", lambda _: [self.mode_var.set("Tour"), self._draw_toggle()])
            lbl_ant             .bind("<Button-1>", lambda _: [self.mode_var.set("Ant"),  self._draw_toggle()])

        lbl_light = ttk.Label(f_mode_container, text = "Light", font = ("Segoe UI", 10, "bold"))
        lbl_light.pack(side = tk.LEFT, padx = (0, 5))

        self.theme_canvas = tk.Canvas(f_mode_container, width = 40, height = 20, highlightthickness = 0)
        self.theme_canvas.pack(side = tk.LEFT)

        lbl_dark = ttk.Label(f_mode_container, text = "Dark", font = ("Segoe UI", 10, "bold"))
        lbl_dark.pack(side = tk.LEFT, padx = (5, 0))

        def toggle_theme(_ = None):
            new_theme = "Dark" if self.theme_var.get() == "Light" else "Light"
            self.theme_var.set(new_theme)
            self._draw_theme_toggle()

        self.theme_canvas   .bind("<Button-1>", toggle_theme)
        lbl_light           .bind("<Button-1>", lambda _: [self.theme_var.set("Light"), self._draw_theme_toggle()])
        lbl_dark            .bind("<Button-1>", lambda _: [self.theme_var.set("Dark"),  self._draw_theme_toggle()])

        ttk.Label(left_frame, text = "What tour is this?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w")

        if      "Watched"   in init_label   : starting_lbl = init_label
        elif    "Random"    in init_label   : starting_lbl = init_label
        elif    init_label == "Usual"       : starting_lbl = "Usual"
        else                                : starting_lbl = "Others"

        self.lbl_var = tk.StringVar(value = starting_lbl if starting_lbl in ["Watched", "Usual"] else "Others")
        self.lbl_boxes = {}

        for opt in ["Usual", "Watched", "Others"]:
            f_opt = ttk.Frame(left_frame)
            f_opt.pack(anchor = "w", pady = 1)

            is_sel      = (self.lbl_var.get() == opt)
            bg_color    = self.fill_color if is_sel else "white"

            box = tk.Canvas(f_opt, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))
            self.lbl_boxes[opt] = box

            if opt == "Others":
                lbl = ttk.Label(f_opt, text = "Others:", font = ("Segoe UI", 10))
                lbl.pack(side = tk.LEFT)

                self.lbl_entry = ttk.Entry(f_opt, width = 20)
                if self.lbl_var.get() == "Others": self.lbl_entry.insert(0, init_label)

                self.lbl_entry.pack(side = tk.LEFT, padx = (4, 0))
                for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_lbl_opt(o))

            else:
                lbl = ttk.Label(f_opt, text = opt, font = ("Segoe UI", 10))
                lbl.pack(side = tk.LEFT)

                for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_lbl_opt(o))

        self.sub_lbl_container = ttk.Frame(left_frame)
        self.sub_lbl_container.pack(fill = tk.BOTH)

        columns_layout = [[
            "Watched OP",
            "Watched ED",
            "Watched IN",
            "Watched IN -Chanting",
            "Watched OPED",
            "Watched 2+8s",
            "Watched 5s",
            "Watched -2009"
        ], [
            "Random OP",
            "Random ED",
            "Random IN",
            "Random OPED",
            "Random Chanting",
            "Other Random",
            "Other Watched",
            "Brute-force"
        ]]

        self.sub_lbl_widgets = {}

        for col_idx, items in enumerate(columns_layout):
            for row_idx, name in enumerate(items):
                item_frame = ttk.Frame(self.sub_lbl_container)
                item_frame.grid(row = row_idx, column = col_idx, padx = 4, sticky = "w")

                is_active = (init_label == name)
                if is_active: self.lbl_var.set(name)

                bg_color    = self.fill_color if is_active else "white"
                box         = tk.Canvas(item_frame, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
                box.pack(side = tk.LEFT, padx = (0, 4))

                self.lbl_boxes[name]    = box
                lbl                     = ttk.Label(item_frame, text = name, font = ("Segoe UI", 10))
                lbl.pack(side = tk.LEFT)
                
                self.sub_lbl_widgets[name] = lbl
                for widget in (box, lbl): widget.bind("<Button-1>", lambda _, n = name: self._select_lbl_opt(n))

        self._update_lbl_state()
        ttk.Label(mid_frame, text = "Are there any new players?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w")

        self.elo_map                        = elo_map or {}
        self.active_players                 = active_players
        has_round_elo, round_elo_players    = self._check_round_elos()
        initial_np                          = "No" if (hasattr(self, "mode_var") and self.mode_var.get() == "Ant") else ("Yes" if has_round_elo else "No")
        self.np_var                         = tk.StringVar(value = initial_np)
        self.np_boxes                       = {}

        for opt in ["No", "Yes"]:
            f_np = ttk.Frame(mid_frame)
            f_np.pack(anchor = "w", pady = 1)

            is_sel      = (self.np_var.get() == opt)
            bg_color    = self.fill_color if is_sel else "white"
            box         = tk.Canvas(f_np, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")

            box.pack(side = tk.LEFT, padx = (0, 4))
            self.np_boxes[opt] = box

            lbl = ttk.Label(f_np, text = opt, font = ("Segoe UI", 10))
            lbl.pack(side = tk.LEFT)

            for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_np_opt(o))

        self.player_container = ttk.Frame(mid_frame)
        self.player_container.pack(fill = tk.BOTH, pady = (4, 0))

        self.player_vars    = {}
        player_list         = sorted(list(active_players), key = str.lower)
        num_players         = len(player_list)
        rows_per_col        = 8 if num_players >= 16 else num_players

        for i, name in enumerate(player_list):
            col                     = i //  rows_per_col
            row                     = i %   rows_per_col
            is_round                = name.lower() in round_elo_players
            var                     = tk.BooleanVar(value = is_round)
            self.player_vars[name]  = var

            item_frame              = ttk.Frame(self.player_container)
            item_frame.grid(row = row, column = col, padx = 4, sticky = "w")

            box = tk.Canvas(item_frame, width = 10, height = 10, bg = "white", highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))

            lbl = ttk.Label(item_frame, text = name, font = ("Segoe UI", 10))
            lbl.pack(side = tk.LEFT)

            for widget in (box, lbl): widget.bind("<Button-1>", lambda _, n = name, b = box: self.toggle_custom_player(n, b))

        self._update_np_state()

        has_extended_delta_data = False
        global_alias_path       = tour_dir / TXT_ALIAS
        players_with_delta      = set()

        if global_alias_path.exists():
            try:
                with open(global_alias_path, "r", encoding = "utf-8") as f_alias:
                    for line in f_alias:
                        if "," in line:
                            parts = [p.strip() for p in line.split(",")]

                            if len(parts) >= 7 and parts[2] != "N/A":
                                players_with_delta.add(parts[0].lower())
                                players_with_delta.add(parts[1].lower())

                existing_players    = [p for p in active_players if p.lower() not in round_elo_players]
                all_needed_players  = set(p.lower() for p in existing_players)

                if sub_candidates                                                           : all_needed_players.update(p.lower() for p in sub_candidates)
                if all_needed_players and all_needed_players.issubset(players_with_delta)   : has_extended_delta_data = True

            except Exception: pass

        suggested_delta_default = "No" if has_extended_delta_data else "Yes"
        self.delta_var          = tk.StringVar(value = suggested_delta_default)
        self.delta_boxes        = {}

        ttk.Label(right_frame, text = "Do you want to fetch Δ data?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w")

        for opt in ["No", "Yes"]:
            f_delta = ttk.Frame(right_frame)
            f_delta.pack(anchor = "w", pady = 1)

            is_sel      = (self.delta_var.get() == opt)
            bg_color    = self.fill_color if is_sel else "white"

            box = tk.Canvas(f_delta, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))
            self.delta_boxes[opt] = box

            lbl = ttk.Label(f_delta, text = opt, font = ("Segoe UI", 10))
            lbl.pack(side = tk.LEFT)

            def make_delta_callback(choice_opt):
                return lambda _: self._select_delta_opt(choice_opt)

            for w in (box, lbl): w.bind("<Button-1>", make_delta_callback(opt))

        self.challonge_var      = tk.StringVar(value = "No")
        self.challonge_boxes    = {}
        self.has_challonge_link = False

        if self.tour_dir and (self.tour_dir / TXT_CODE).exists():
            try:
                with open(self.tour_dir / TXT_CODE, "r", encoding = "utf-8") as f_code:
                    for line in f_code:
                        if re.search(r"(?:https?://)?(?:[\w-]+\.)?challonge\.com/\S+", line, re.IGNORECASE):
                            self.has_challonge_link = True
                            break
            except Exception: pass

        if self.has_challonge_link:
            ttk.Label(right_frame, text = "Do you want to fetch Challonge data?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w", pady = (5, 0))

            for opt in ["No", "Yes"]:
                f_chal = ttk.Frame(right_frame)
                f_chal.pack(anchor = "w", pady = 1)

                is_sel      = (self.challonge_var.get() == opt)
                bg_color    = self.fill_color if is_sel else "white"

                box = tk.Canvas(f_chal, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
                box.pack(side = tk.LEFT, padx = (0, 4))
                self.challonge_boxes[opt] = box

                lbl = ttk.Label(f_chal, text = opt, font = ("Segoe UI", 10))
                lbl.pack(side = tk.LEFT)

                for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_challonge_opt(o))

        self.dry_label_widget = ttk.Label(right_frame, text = "", font = ("Segoe UI", 10, "bold"))
        self.dry_label_widget.pack(anchor = "w", pady = (5, 0))

        self.dry_options_container = ttk.Frame(right_frame)
        self.dry_options_container.pack(anchor = "w")

        self.dry_var    = tk.StringVar(value = "No")
        self.dry_boxes  = {}

        hako_cert_path      = script_dir / DIR_CREDS / FILE_HAKO
        self.is_hako        = hako_cert_path.exists()
        self.share_var      = tk.StringVar(value = "No")
        self.share_boxes    = {}

        if self.is_hako:
            ttk.Label(right_frame, text = "Do you want to share the Stats site?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w", pady = (5, 0))

            for opt in ["No", "Yes"]:
                f_share = ttk.Frame(right_frame)
                f_share.pack(anchor = "w", pady = 1)

                is_sel      = (self.share_var.get() == opt)
                bg_color    = self.fill_color if is_sel else "white"

                box = tk.Canvas(f_share, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
                box.pack(side = tk.LEFT, padx = (0, 4))
                self.share_boxes[opt] = box

                lbl = ttk.Label(f_share, text = opt, font = ("Segoe UI", 10))
                lbl.pack(side = tk.LEFT)

                for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_share_opt(o))

        ttk.Label(right_frame, text = "What are the comma-separated guess rate threshold values?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w", pady = (5, 0))

        self.th_var     = tk.StringVar(value = "default")
        self.th_boxes   = {}

        f_th1 = ttk.Frame(right_frame)
        f_th1.pack(anchor = "w")

        box_th1 = tk.Canvas(f_th1, width = 10, height = 10, bg = self.fill_color, highlightthickness = 1, highlightbackground = "black")
        box_th1.pack(side = tk.LEFT, padx = (0, 4))
        self.th_boxes["default"] = box_th1

        lbl_th1 = ttk.Label(f_th1, text = "Use the default threshold values", font = ("Segoe UI", 10))
        lbl_th1.pack(side = tk.LEFT)

        for w in (box_th1, lbl_th1): w.bind("<Button-1>", lambda _: self._select_th_opt("default"))

        f_th2 = ttk.Frame(right_frame)
        f_th2.pack(anchor = "w")

        box_th2 = tk.Canvas(f_th2, width = 10, height = 10, bg = "white", highlightthickness = 1, highlightbackground = "black")
        box_th2.pack(side = tk.LEFT, padx = (0, 4))

        self.th_boxes["custom"] = box_th2

        lbl_th2 = ttk.Label(f_th2, text = "Use custom threshold values:", font = ("Segoe UI", 10))
        lbl_th2.pack(side = tk.LEFT)

        self.th_entry = ttk.Entry(f_th2, width = 25)
        self.th_entry.insert(0, default_th)
        self.th_entry.pack(side = tk.LEFT, padx = (4, 0))

        for w in (box_th2, lbl_th2): w.bind("<Button-1>", lambda _: self._select_th_opt("custom"))
        self._update_th_state()

        ttk.Label(right_frame, text = "How many rounds have elapsed?", font = ("Segoe UI", 10, "bold")).pack(anchor = "w", pady = (5, 0))

        self.spin = CustomSpinbox(right_frame, from_ = 1, to = 6, initial_val = baseline_initial)
        self.spin.pack(anchor = "w")

        self.sub_vars = {}
        self.tour_dir = tour_dir

        if sub_candidates and original_players_list:
            sorted_subs         = sorted(list(sub_candidates),          key = str.lower)
            sorted_originals    = sorted(list(original_players_list),   key = str.lower)
            saved_subs_map      = {}

            if tour_dir and (tour_dir / TXT_SUB).exists():
                with open(tour_dir / TXT_SUB, "r", encoding = "utf-8") as f:
                    for line in f:
                        if "," in line:
                            s_name, o_name                          = line.strip().split(",", 1)
                            saved_subs_map[s_name.strip().lower()]  = o_name.strip()

            for sub_name in sorted_subs:
                f_sub = ttk.Frame(right_frame)
                f_sub.pack(anchor = "w", pady = (5, 0)) 

                lbl = ttk.Label(f_sub, text = f"Who is {sub_name} subbing for?", font = ("Segoe UI", 10, "bold"))
                lbl.pack(anchor = "w")

                choice_var = tk.StringVar()
                saved_orig = saved_subs_map.get(sub_name.lower())

                if saved_orig and any(p.lower() == saved_orig.lower() for p in sorted_originals)    : choice_var.set(next(p for p in sorted_originals if p.lower() == saved_orig.lower()))
                else                                                                                : choice_var.set(sorted_originals[0] if sorted_originals else "")

                self.sub_vars[sub_name] = choice_var

                combo_frame = tk.Frame(f_sub, bg = "white", bd = 1, relief = "solid")
                combo_frame.pack(anchor = "w")

                entry = tk.Entry(combo_frame, textvariable = choice_var, bg = "white", fg = "black", font = ("Segoe UI", 10), justify = "center", bd = 0, state = "readonly")
                entry.pack(side = tk.LEFT)

                arrow_btn = tk.Canvas(combo_frame, width = 25, height = 25, bg = "black", highlightthickness = 0, borderwidth = 0, cursor = "hand2")
                arrow_btn.create_polygon(7, 10, 17, 10, 12, 16, fill = "white")
                arrow_btn.pack(side = tk.RIGHT)

                def make_show_menu(s_players, c_var):
                    return lambda event: [
                        menu := tk.Menu(self, tearoff = 0),
                        *[menu.add_command(label = p, command = lambda val = p: c_var.set(val)) for p in s_players],
                        menu.post(event.x_root, event.y_root)
                    ]

                show_menu_func = make_show_menu(sorted_originals, choice_var)

                arrow_btn   .bind("<Button-1>", show_menu_func)
                entry       .bind("<Button-1>", show_menu_func)

        self._draw_theme_toggle()
        if self.has_ant_creds   : self._draw_toggle                 ()
        else                    : self._update_dry_or_push_section  ()

        def on_close_cancel():
            self.result = None
            self.destroy()

        self.protocol       ("WM_DELETE_WINDOW", on_close_cancel)
        self.grab_set       ()
        self.wait_window    ()

    def _draw_toggle(self):
        if not hasattr(self, 'toggle_canvas'): return
        self.toggle_canvas.delete("all")

        is_ant      = (self.mode_var.get() == "Ant")
        track_color = self.fill_color if is_ant else "gray60"

        self.toggle_canvas.create_oval      (2,     2, 18, 18, fill = track_color, outline = track_color)
        self.toggle_canvas.create_oval      (22,    2, 38, 18, fill = track_color, outline = track_color)
        self.toggle_canvas.create_rectangle (10,    2, 30, 18, fill = track_color, outline = track_color)

        if is_ant   : self.toggle_canvas.create_oval(22,    2, 38, 18, fill = "white", outline = "black")
        else        : self.toggle_canvas.create_oval(2,     2, 18, 18, fill = "white", outline = "black")

        self._update_dry_or_push_section()

    def _draw_theme_toggle(self):
        if not hasattr(self, 'theme_canvas'): return
        self.theme_canvas.delete("all")

        is_dark     = (self.theme_var.get() == "Dark")
        track_color = self.fill_color if is_dark else "gray60"

        self.theme_canvas.create_oval       (2,     2, 18, 18, fill = track_color, outline = track_color)
        self.theme_canvas.create_oval       (22,    2, 38, 18, fill = track_color, outline = track_color)
        self.theme_canvas.create_rectangle  (10,    2, 30, 18, fill = track_color, outline = track_color)

        if is_dark  : self.theme_canvas.create_oval(22, 2, 38, 18, fill = "white", outline = "black")
        else        : self.theme_canvas.create_oval(2,  2, 18, 18, fill = "white", outline = "black")

    def _update_dry_or_push_section(self):
        is_ant      = (self.mode_var.get() == "Ant")
        new_label   = "Do you want to push this to the spreadsheet?" if is_ant else "Do you want to use Dry's script?"

        self.dry_label_widget.configure(text = new_label)
        options = ["No", "Yes"] if is_ant else ["No", "Yes, run ngm_local.py", "Yes, run ngm_stats.py"]

        for child in self.dry_options_container.winfo_children(): child.destroy()

        self.dry_boxes.clear()
        if self.dry_var.get() not in options: self.dry_var.set("No")

        for opt in options:
            f_dry = ttk.Frame(self.dry_options_container)
            f_dry.pack(anchor = "w", pady = 1)

            is_sel      = (self.dry_var.get() == opt)
            bg_color    = self.fill_color if is_sel else "white"

            box = tk.Canvas(f_dry, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))
            self.dry_boxes[opt] = box

            lbl = ttk.Label(f_dry, text = opt, font = ("Segoe UI", 10))
            lbl.pack(side = tk.LEFT)

            for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_dry_opt(o))

    def _select_lbl_opt(self, opt):
        self.lbl_var.set(opt)
        for k, box in self.lbl_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")
        self._update_lbl_state()

    def _select_dry_opt(self, opt):
        self.dry_var.set(opt)
        for k, box in self.dry_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")

    def _select_share_opt(self, opt):
        self.share_var.set(opt)
        for k, box in self.share_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")

    def _select_th_opt(self, opt):
        self.th_var.set(opt)
        for k, box in self.th_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")
        self._update_th_state()

    def _select_np_opt(self, opt):
        self.np_var.set(opt)
        for k, box in self.np_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")
        self._update_np_state()

    def _update_lbl_state(self):
        current_selection   = self.lbl_var.get()
        is_others_active    = (current_selection == "Others" or current_selection in getattr(self, 'sub_lbl_widgets', {}))
        state               = "normal" if is_others_active else "disabled"

        if current_selection == "Others"    : self.lbl_entry.configure(state = "normal")
        else                                : self.lbl_entry.configure(state = "disabled")

        for name, lbl in getattr(self, 'sub_lbl_widgets', {}).items():
            box = self.lbl_boxes.get(name)

            if state == "disabled":
                lbl.configure(state = "disabled")
                if box: box.configure(bg = "gray75")

            else:
                lbl.configure(state = "normal")
                if box: box.configure(bg = self.fill_color if current_selection == name else "white")

    def _update_th_state(self):
        if self.th_var.get() == "custom"    : self.th_entry.configure(state = "normal")
        else                                : self.th_entry.configure(state = "disabled")

    def _update_np_state(self):
        state = "normal" if self.np_var.get() == "Yes" else "disabled"

        for child in self.player_container.winfo_children():
            for w in child.winfo_children():
                if isinstance(w, tk.Canvas):
                    if state == "disabled": w.configure(bg = "gray75")

                    else:
                        name = child.winfo_children()[1].cget("text")
                        w.configure(bg = self.fill_color if self.player_vars[name].get() else "white")

                elif isinstance(w, ttk.Label): w.configure(state = state)

    def toggle_custom_player(self, name, box):
        if self.np_var.get() != "Yes": self._select_np_opt("Yes")
        new_val = not self.player_vars[name].get()
        self.player_vars[name].set(new_val)
        color = self.fill_color if new_val else "white"
        box.configure(bg = color)

    def _select_delta_opt(self, opt):
        self.delta_var.set(opt)
        for k, box in self.delta_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")

    def _select_challonge_opt(self, opt):
        self.challonge_var.set(opt)
        for k, box in self.challonge_boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")

    def on_confirm(self):
        if self.tour_dir:
            try:
                cfg_path = self.tour_dir / TXT_CONFIG
                cfg_path.parent.mkdir(parents = True, exist_ok = True)
                with open(cfg_path, "w", encoding = "utf-8") as f: f.write(f"mode    = {self.mode_var.get()}\ntheme   = {self.theme_var.get()}\n")
            except Exception: pass

        try                 : base_exp = int(self.spin.get())
        except ValueError   : base_exp = 1

        tour_label      = self.lbl_entry    .get() if self.lbl_var  .get() == "Others" else self.lbl_var.get()
        th_str          = self.th_entry     .get() if self.th_var   .get() == "custom" else "default"
        selected_new    = [name for name, var in self.player_vars.items() if var.get()] if self.np_var.get() == "Yes" else []
        sub_results     = {sub_name: var.get() for sub_name, var in self.sub_vars.items()}
        dry_choice      = self.dry_var      .get()
        delta_choice    = self.delta_var    .get()
        self.result     = {
            "mode_choice"       : self.mode_var.get() if self.has_ant_creds else "Tour",
            "theme_choice"      : self.theme_var.get(),
            "tour_label"        : tour_label, 
            "th_str"            : th_str, 
            "base_exp"          : base_exp, 
            "selected_new"      : selected_new, 
            "sub_results"       : sub_results, 
            "dry_choice"        : dry_choice,
            "delta_choice"      : delta_choice,
            "share_choice"      : self.share_var        .get(),
            "challonge_choice"  : self.challonge_var    .get()
        }

        if self.tour_dir and sub_results:
            existing_lines = []

            if (self.tour_dir / TXT_SUB).exists():
                with open(self.tour_dir / TXT_SUB, "r", encoding = "utf-8") as f:
                    for line in f:
                        if "," in line:
                            s_part, _ = line.split(",", 1)
                            if s_part.strip().lower() not in [s.lower() for s in sub_results]: existing_lines.append(line.strip())

            for s_name, r_name in sub_results.items()                           : existing_lines.append(f"{s_name}, {r_name}")
            with open(self.tour_dir / TXT_SUB, "w", encoding = "utf-8") as f : f.write("\n".join(existing_lines) + "\n")

        super().on_confirm()

    def _check_round_elos(self):
        has_round_elo       = False
        round_elo_players   = set()

        if self.elo_map:
            for p in self.active_players:
                p_low = p.lower()

                if p_low in self.elo_map:
                    try:
                        val = float(self.elo_map[p_low])

                        if val.is_integer():
                            has_round_elo = True
                            round_elo_players.add(p_low)

                    except ValueError: pass

        return has_round_elo, round_elo_players

class AskPlayerSelectionDialog(UnifiedDialog):
    def __init__(self, parent, title, prompt, options):
        super().__init__(parent, title, prompt)

        self.selected_option    = tk.StringVar(value = options[0] if options else "")
        self.fill_color         = "#000000"
        self.boxes              = {}

        for opt in options:
            f_opt = ttk.Frame(self.container)
            f_opt.pack(anchor = "w", pady = 2)

            is_sel      = (self.selected_option.get() == opt)
            bg_color    = self.fill_color if is_sel else "white"

            box = tk.Canvas(f_opt, width = 10, height = 10, bg = bg_color, highlightthickness = 1, highlightbackground = "black")
            box.pack(side = tk.LEFT, padx = (0, 4))
            self.boxes[opt] = box

            lbl = ttk.Label(f_opt, text = opt, font = ("Segoe UI", 10))
            lbl.pack(side = tk.LEFT)

            for w in (box, lbl): w.bind("<Button-1>", lambda _, o = opt: self._select_opt(o))

        self.protocol       ("WM_DELETE_WINDOW", lambda: [setattr(self, 'result_selection', None), self.destroy()])
        self.grab_set       ()
        self.wait_window    ()

    def _select_opt(self, opt):
        self.selected_option.set(opt)
        for k, box in self.boxes.items(): box.configure(bg = self.fill_color if k == opt else "white")

    def on_confirm(self):
        self.result_selection = self.selected_option.get()
        super().on_confirm()