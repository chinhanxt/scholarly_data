import sys
import os
import re
import csv
import json
import threading
import time
import unicodedata
from datetime import datetime
import pandas as pd
import openpyxl
import customtkinter as ctk
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from scholarly import scholarly, ProxyGenerator

# Set appearance mode and color theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

def extract_venue(citation_str):
    """Parse venue name from Google Scholar snippet citation string."""
    if not citation_str or not isinstance(citation_str, str):
        return ""
    parts = [p.strip() for p in citation_str.split(',')]
    first_part = parts[0]
    
    if ' - ' in first_part:
        subparts = first_part.split(' - ')
        if len(subparts) > 1:
            first_part = subparts[1]
            
    cleaned = re.sub(r'\s*\d+\s*\([^)]*\).*', '', first_part)
    cleaned = re.sub(r'\s*\d+.*', '', cleaned)
    cleaned = cleaned.replace("…", "").strip()
    return cleaned

def extract_author_id(url_or_name):
    """Extract Google Scholar author ID from a citation profile URL or return text."""
    if "citations" in url_or_name or "user=" in url_or_name:
        match = re.search(r'user=([^&]+)', url_or_name)
        if match:
            return match.group(1), True
    if len(url_or_name) == 12 and re.match(r'^[a-zA-Z0-9_-]{12}$', url_or_name):
        return url_or_name, True
    return url_or_name, False


class ExtensionRankMatcher:
    """Manages parsing of Rapid-Journal-Quality-Check compiled databases (Names, Acronyms, ISSNs)

    and retrieves rankings dynamically.
    """
    def __init__(self, data_dir):
        self.names_str = ""
        self.acro_str = ""
        self.issns_str = ""
        self.loaded = False
        self.load_data(data_dir)

    def load_data(self, data_dir):
        try:
            names_path = os.path.join(data_dir, "ccf.FullRank_Names.js")
            acro_path = os.path.join(data_dir, "ccf.FullRank_Acro.js")
            issns_path = os.path.join(data_dir, "ccf.FullRank_ISSNs.js")
            
            # Fallback to .txt if JS is not found
            if not (os.path.exists(names_path) and os.path.exists(acro_path)):
                names_path = os.path.join(data_dir, "Names.txt")
                acro_path = os.path.join(data_dir, "Acro.txt")
                issns_path = os.path.join(data_dir, "ISSNs.txt")
                
            if os.path.exists(names_path):
                with open(names_path, 'r', encoding='latin-1') as f:
                    content = f.read()
                start = content.find('"')
                end = content.rfind('"')
                self.names_str = content[start+1:end]
                
            if os.path.exists(acro_path):
                with open(acro_path, 'r', encoding='latin-1') as f:
                    content = f.read()
                start = content.find('"')
                end = content.rfind('"')
                self.acro_str = content[start+1:end]

            if os.path.exists(issns_path):
                with open(issns_path, 'r', encoding='latin-1') as f:
                    content = f.read()
                start = content.find('"')
                end = content.rfind('"')
                self.issns_str = content[start+1:end]

            if self.names_str or self.acro_str:
                self.loaded = True
                return True, f"Loaded databases: Names len={len(self.names_str)}, Acro len={len(self.acro_str)}"
            return False, "No database files found in the extension directory."
        except Exception as e:
            return False, f"Failed loading databases: {str(e)}"

    def normalize(self, name):
        if not name or not isinstance(name, str):
            return ""
        name = name.upper()
        name = name.replace("&AMP;", "&")
        name = name.replace(" AND ", "")
        if name.startswith("THE "):
            name = name[4:]
        if name.endswith(", THE"):
            name = name[:-5]
        name = unicodedata.normalize('NFD', name)
        name = re.sub(r'[^A-Z0-9]', '', name)
        return name

    def parse_names_entry(self, pos):
        """Helper to extract rank fields from Names database at a given character position."""
        ranks = {}
        
        def get_field(start_delim, end_delim):
            s = self.names_str.find(start_delim, pos)
            if s == -1: 
                return ""
            # Ensure we do not bleed into the next entry (separated by X_X)
            next_entry = self.names_str.find("X_X", pos + 3)
            if next_entry != -1 and s > next_entry:
                return ""
            e = self.names_str.find(end_delim, s)
            if e == -1: 
                return ""
            val = self.names_str[s + len(start_delim) : e].strip()
            return val if val != "NA" else ""

        ranks['SJR_Q'] = get_field(r'\1/', r'\2/')
        ranks['H_Index'] = get_field(r'\2/', r'\3/')
        ranks['VHB'] = get_field(r'\3/', r'\4/')
        ranks['FNEGE'] = get_field(r'\4/', r'\5/')
        ranks['CoNRS'] = get_field(r'\5/', r'\6/')
        ranks['HCERES'] = get_field(r'\6/', r'\7/')
        ranks['CORE'] = get_field(r'\7/', r'\8/')
        ranks['CORE_source'] = get_field(r'\8/', r'\9/')
        ranks['CORE_Conf'] = get_field(r'\9/', r'\10/')
        ranks['CCF'] = get_field(r'\10/', r'\11/')
        ranks['DAEN'] = get_field(r'\11/', r'\12/')
        ranks['AJG'] = get_field(r'\12/', r'\13/')
        ranks['JCR'] = get_field(r'\13/', r'\14/')
        ranks['SNIP'] = get_field(r'\14/', r'\15/')
        ranks['SJR'] = get_field(r'\15/', r'\16/')
        ranks['CiteScore'] = get_field(r'\16/', r'\17/')
        ranks['ABDC'] = get_field(r'\17/', r'\18/')
        ranks['FT50'] = get_field(r'\18/', r'\19/')
        
        return {k: v for k, v in ranks.items() if v}

    def match_venue(self, venue_raw):
        if not self.loaded or not venue_raw:
            return {}

        # 1. Look for acronyms first (words in venue_raw)
        words = re.findall(r'\b[A-Za-z0-9*-]+\b', venue_raw)
        matched_acro = None
        matched_acro_rank = None
        matched_acro_title = None

        for w in words:
            w_norm = self.normalize(w)
            if not w_norm:
                continue
            pos = self.acro_str.find('X_X' + w_norm + r'\1/')
            if pos != -1:
                s = self.acro_str.find(r'\1/', pos)
                e = self.acro_str.find(r'\2/', pos)
                matched_acro_rank = self.acro_str[s+3:e]
                
                title_s = self.acro_str.find(r'\2/', pos)
                title_e = self.acro_str.find(r'\3/', pos)
                matched_acro_title = self.acro_str[title_s+3:title_e]
                matched_acro = w
                break

        # Normalize the raw venue name
        venue_norm = self.normalize(venue_raw)
        
        # If acronym matched: try to fetch full ranks using the matched full title
        if matched_acro_title:
            title_norm = self.normalize(matched_acro_title)
            pos = self.names_str.find('X_X' + title_norm + r'\1/')
            if pos != -1:
                ranks = self.parse_names_entry(pos)
                if 'CORE_Conf' not in ranks or not ranks['CORE_Conf']:
                    ranks['CORE_Conf'] = matched_acro_rank
                ranks['MatchedBy'] = f"Acronym: {matched_acro}"
                ranks['MatchedTitle'] = matched_acro_title
                return ranks
            else:
                return {
                    'CORE_Conf': matched_acro_rank,
                    'MatchedBy': f"Acronym: {matched_acro}",
                    'MatchedTitle': matched_acro_title
                }

        # 2. Try exact name match in Names
        pos = self.names_str.find('X_X' + venue_norm + r'\1/')
        if pos != -1:
            ranks = self.parse_names_entry(pos)
            ranks['MatchedBy'] = "Exact Title"
            ranks['MatchedTitle'] = venue_raw
            return ranks

        # 3. Substring matching fallback
        if len(venue_norm) > 10:
            # Check if any name entry is in venue_norm
            # To keep it extremely fast, we look for parts
            pass

        return {}


class ScholarScraperApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        self.title("Google Scholar Profile Scraper & Ranking Matcher")
        self.geometry("1260x780")
        self.minsize(1100, 680)
        
        # Threading & Data state variables
        self.scraping_thread = None
        self.stop_requested = False
        self.choice_event = threading.Event()
        self.selected_candidate_idx = -1
        
        # Data storage
        self.all_scraped_data = []
        self.current_author_info = {}
        self.scraped_json_str = ""
        
        # Initialize extension matcher relative to script path
        base_dir = os.path.dirname(os.path.abspath(__file__))
        data_dir = os.path.join(base_dir, "Rapid-Journal-Quality-Check-main", "data")
        self.matcher = ExtensionRankMatcher(data_dir)
        
        # UI Configuration variables
        self.search_filter_var = tk.StringVar()
        self.min_year_var = tk.StringVar()
        self.max_year_var = tk.StringVar()
        self.rank_filter_var = tk.StringVar(value="Tất cả hạng")
        self.qty_filter_var = tk.StringVar(value="Tất cả")
        self.enable_matching_var = tk.BooleanVar(value=True)
        self.proxy_type_var = tk.StringVar(value="None")
        self.scraper_api_key_var = tk.StringVar()
        self.retries_var = tk.StringVar(value="2")
        self.sleep_time_var = tk.StringVar(value="1.5")
        
        self.setup_ui()
        self.load_databases()

    def setup_ui(self):
        # Configure Grid Layout (1 row, 2 columns: Sidebar & Main panel)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        
        # --- SIDEBAR FRAME ---
        self.sidebar_frame = ctk.CTkFrame(self, width=330, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(9, weight=1) # fill empty space
        
        # App Title
        self.app_title_lbl = ctk.CTkLabel(
            self.sidebar_frame, 
            text="🎓 Scholar Matcher v2.5", 
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.app_title_lbl.grid(row=0, column=0, padx=20, pady=(20, 10), sticky="w")
        
        # --- CHỨC NĂNG 1: THU THẬP DỮ LIỆU ---
        self.scrape_section_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.scrape_section_frame.grid(row=1, column=0, padx=20, pady=5, sticky="ew")
        
        ctk.CTkLabel(
            self.scrape_section_frame, 
            text="CHỨC NĂNG 1: CÀO TOÀN BỘ DỮ LIỆU", 
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#3498db"
        ).pack(anchor="w", pady=(5, 5))
        
        # Input Section
        ctk.CTkLabel(self.scrape_section_frame, text="Nhập URL, ID hoặc Tên tác giả:", font=ctk.CTkFont(size=11)).pack(anchor="w")
        self.input_entry = ctk.CTkEntry(
            self.scrape_section_frame, 
            placeholder_text="Dán link hoặc nhập tên tác giả...",
            width=280
        )
        self.input_entry.pack(fill="x", pady=2)
        
        # Scraping limit
        ctk.CTkLabel(self.scrape_section_frame, text="Giới hạn cào tối đa:", font=ctk.CTkFont(size=11)).pack(anchor="w", pady=(5, 0))
        self.limit_combo = ctk.CTkComboBox(self.scrape_section_frame, values=["50", "100", "200", "500", "Unlimited"], width=280)
        self.limit_combo.set("100")
        self.limit_combo.pack(fill="x", pady=2)
        
        # Deep Mode Switch
        self.mode_switch = ctk.CTkSwitch(
            self.scrape_section_frame, 
            text="Deep Mode (Cào chi tiết - Chậm)", 
            onvalue="deep", 
            offvalue="fast",
            font=ctk.CTkFont(size=11)
        )
        self.mode_switch.pack(anchor="w", pady=3)
        self.mode_switch.deselect()
        
        # Switch for rankings matching
        self.matching_switch = ctk.CTkSwitch(
            self.scrape_section_frame, 
            text="Bật đối chiếu xếp hạng (SJR, CORE, CCF...)", 
            variable=self.enable_matching_var,
            onvalue=True,
            offvalue=False,
            font=ctk.CTkFont(size=11, weight="bold"),
            progress_color="#e67e22",
            command=self.on_match_switch_toggled
        )
        self.matching_switch.pack(anchor="w", pady=4)
        
        # Run Action Buttons
        self.run_btn = ctk.CTkButton(
            self.scrape_section_frame, 
            text="🚀 BẮT ĐẦU CÀO DỮ LIỆU", 
            font=ctk.CTkFont(weight="bold"), 
            fg_color="#2ecc71",
            hover_color="#27ae60",
            command=self.start_scraping
        )
        self.run_btn.pack(fill="x", pady=5)
        
        self.stop_btn = ctk.CTkButton(
            self.scrape_section_frame, 
            text="⏹️ Dừng cào", 
            fg_color="#c0392b", 
            hover_color="#e74c3c", 
            state="disabled",
            command=self.stop_scraping
        )
        self.stop_btn.pack(fill="x", pady=2)
        
        # Divider Line
        self.divider = ctk.CTkFrame(self.sidebar_frame, height=2, fg_color="#34495e")
        self.divider.grid(row=2, column=0, padx=20, pady=10, sticky="ew")
        
        # --- CƠ SỞ DỮ LIỆU TÍCH HỢP TỰ ĐỘNG ---
        self.db_lbl_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.db_lbl_frame.grid(row=3, column=0, padx=20, pady=5, sticky="ew")
        
        ctk.CTkLabel(
            self.db_lbl_frame, 
            text="📁 CƠ SỞ DỮ LIỆU TỰ ĐỘNG", 
            font=ctk.CTkFont(size=12, weight="bold"), 
            text_color="#e67e22"
        ).pack(anchor="w", pady=(0, 5))
        
        self.db_status_names_lbl = ctk.CTkLabel(
            self.db_lbl_frame, 
            text="⌛ Đang tải dữ liệu tạp chí...", 
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        self.db_status_names_lbl.pack(anchor="w", pady=2)
        
        self.db_status_acro_lbl = ctk.CTkLabel(
            self.db_lbl_frame, 
            text="⌛ Đang tải dữ liệu hội nghị...", 
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        self.db_status_acro_lbl.pack(anchor="w", pady=2)
        
        # Status Box & Progress
        self.status_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.status_frame.grid(row=10, column=0, padx=20, pady=15, sticky="ew")
        
        self.status_lbl = ctk.CTkLabel(self.status_frame, text="Trạng thái: Sẵn sàng", text_color="#2ecc71", font=ctk.CTkFont(size=12))
        self.status_lbl.pack(anchor="w", pady=(0, 2))
        
        self.progress_bar = ctk.CTkProgressBar(self.status_frame, width=280)
        self.progress_bar.pack(fill="x", pady=5)
        self.progress_bar.set(0)
        
        # --- MAIN CONTENT AREA ---
        self.main_tabview = ctk.CTkTabview(self)
        self.main_tabview.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        
        self.main_tabview.add("Danh sách bài báo")
        self.main_tabview.add("Xem trước JSON thô")
        self.main_tabview.add("Thống kê & Phân tích")
        self.main_tabview.add("Cấu hình hệ thống")
        
        self.setup_table_tab()
        self.setup_json_tab()
        self.setup_stats_tab()
        self.setup_settings_tab()

    def setup_table_tab(self):
        tab = self.main_tabview.tab("Danh sách bài báo")
        
        # Configure layout inside tab
        tab.grid_rowconfigure(1, weight=1)
        tab.grid_columnconfigure(0, weight=1)
        
        # --- CHỨC NĂNG 2: BỘ LỌC DỮ LIỆU ---
        self.filter_bar = ctk.CTkFrame(tab, height=75)
        self.filter_bar.grid(row=0, column=0, sticky="ew", pady=(0, 10), padx=5)
        
        # Title of Section
        self.filter_title_lbl = ctk.CTkLabel(
            self.filter_bar, 
            text="CHỨC NĂNG 2: BỘ LỌC BÀI BÁO, NĂM & SỐ LƯỢNG (DỮ LIỆU ĐÃ CÀO)", 
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#e74c3c"
        )
        self.filter_title_lbl.grid(row=0, column=0, columnspan=12, padx=10, pady=(5, 0), sticky="w")
        
        # Filter: Search keyword
        ctk.CTkLabel(self.filter_bar, text="Từ khóa:", font=ctk.CTkFont(size=11)).grid(row=1, column=0, padx=(10, 5), pady=5, sticky="w")
        self.filter_search_entry = ctk.CTkEntry(self.filter_bar, width=150, placeholder_text="Tên bài báo, tác giả...", textvariable=self.search_filter_var, font=ctk.CTkFont(size=11))
        self.filter_search_entry.grid(row=1, column=1, padx=5, pady=5)
        
        # Filter: Min Year
        ctk.CTkLabel(self.filter_bar, text="Năm từ:", font=ctk.CTkFont(size=11)).grid(row=1, column=2, padx=(10, 5), pady=5, sticky="w")
        self.filter_min_yr = ctk.CTkEntry(self.filter_bar, width=50, placeholder_text="2020", textvariable=self.min_year_var, font=ctk.CTkFont(size=11))
        self.filter_min_yr.grid(row=1, column=3, padx=5, pady=5)
        
        # Filter: Max Year
        ctk.CTkLabel(self.filter_bar, text="Đến:", font=ctk.CTkFont(size=11)).grid(row=1, column=4, padx=(5, 5), pady=5, sticky="w")
        self.filter_max_yr = ctk.CTkEntry(self.filter_bar, width=50, placeholder_text="2026", textvariable=self.max_year_var, font=ctk.CTkFont(size=11))
        self.filter_max_yr.grid(row=1, column=5, padx=5, pady=5)
        
        # Filter: Rank
        self.filter_rank_lbl = ctk.CTkLabel(self.filter_bar, text="Hạng:", font=ctk.CTkFont(size=11))
        self.filter_rank_lbl.grid(row=1, column=6, padx=(10, 5), pady=5, sticky="w")
        self.filter_rank_combo = ctk.CTkOptionMenu(
            self.filter_bar, 
            values=["Tất cả hạng", "Q1", "Q2", "Q3", "Q4", "A*", "A", "B", "C", "Unranked"],
            variable=self.rank_filter_var,
            width=100,
            font=ctk.CTkFont(size=11)
        )
        self.filter_rank_combo.grid(row=1, column=7, padx=5, pady=5)
        
        # Filter: Quantity limit
        ctk.CTkLabel(self.filter_bar, text="Số lượng:", font=ctk.CTkFont(size=11)).grid(row=1, column=8, padx=(10, 5), pady=5, sticky="w")
        self.filter_qty_combo = ctk.CTkOptionMenu(
            self.filter_bar,
            values=["Tất cả", "Top 10 (Trích dẫn)", "Top 25 (Trích dẫn)", "Top 50 (Trích dẫn)", "Top 100 (Trích dẫn)"],
            variable=self.qty_filter_var,
            width=130,
            font=ctk.CTkFont(size=11)
        )
        self.filter_qty_combo.grid(row=1, column=9, padx=5, pady=5)
        
        # Filter actions
        self.apply_filter_btn = ctk.CTkButton(self.filter_bar, text="Lọc ngay", width=70, height=26, font=ctk.CTkFont(size=11, weight="bold"), command=self.apply_filters)
        self.apply_filter_btn.grid(row=1, column=10, padx=(15, 5), pady=5)
        
        self.clear_filter_btn = ctk.CTkButton(self.filter_bar, text="Xóa lọc", width=60, height=26, font=ctk.CTkFont(size=11), fg_color="gray", hover_color="#6e6e6e", command=self.clear_filters)
        self.clear_filter_btn.grid(row=1, column=11, padx=5, pady=5)
        
        # --- TREEVIEW TABLE ---
        self.table_container = ctk.CTkFrame(tab, corner_radius=10)
        self.table_container.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
        
        # Style treeview
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
                        background="#2a2d2e",
                        foreground="#eaeaea",
                        rowheight=32,
                        fieldbackground="#2a2d2e",
                        gridcolor="#383b3c",
                        font=("Arial", 11),
                        borderwidth=0)
        style.map('Treeview', background=[('selected', '#1f538d')])
        
        style.configure("Treeview.Heading",
                        background="#1f2122",
                        foreground="white",
                        relief="flat",
                        font=("Arial", 11, "bold"))
        style.map("Treeview.Heading",
                  background=[('active', '#2d3031')])
        
        # Create Treeview
        columns = ("Title", "Authors", "Extracted Venue", "Year", "Citations", "Matched Rank", "Reason")
        self.tree = ttk.Treeview(self.table_container, columns=columns, show="headings", selectmode="browse")
        
        # Headers & Columns definition
        self.tree.heading("Title", text="Tên bài báo", anchor="w")
        self.tree.heading("Authors", text="Tác giả", anchor="w")
        self.tree.heading("Extracted Venue", text="Tạp chí/Hội nghị", anchor="w")
        self.tree.heading("Year", text="Năm", anchor="center")
        self.tree.heading("Citations", text="Trích dẫn", anchor="center")
        self.tree.heading("Matched Rank", text="Phân hạng (Badge)", anchor="center")
        self.tree.heading("Reason", text="Cơ sở đối chiếu", anchor="w")
        
        self.tree.column("Title", width=340, minwidth=200, anchor="w")
        self.tree.column("Authors", width=160, minwidth=100, anchor="w")
        self.tree.column("Extracted Venue", width=180, minwidth=100, anchor="w")
        self.tree.column("Year", width=65, minwidth=50, anchor="center")
        self.tree.column("Citations", width=75, minwidth=50, anchor="center")
        self.tree.column("Matched Rank", width=220, minwidth=120, anchor="w")
        self.tree.column("Reason", width=160, minwidth=100, anchor="w")
        
        # Scrollbars
        self.tree_vsb = ttk.Scrollbar(self.table_container, orient="vertical", command=self.tree.yview)
        self.tree_hsb = ttk.Scrollbar(self.table_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.tree_vsb.set, xscrollcommand=self.tree_hsb.set)
        
        # Grid layout for table elements
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree_vsb.grid(row=0, column=1, sticky="ns")
        self.tree_hsb.grid(row=1, column=0, sticky="ew")
        
        self.table_container.grid_rowconfigure(0, weight=1)
        self.table_container.grid_columnconfigure(0, weight=1)
        
        # --- EXPORT & FOOTER CONTROLS ---
        self.footer_frame = ctk.CTkFrame(tab, height=50, fg_color="transparent")
        self.footer_frame.grid(row=2, column=0, sticky="ew", pady=(10, 0), padx=5)
        
        self.showing_lbl = ctk.CTkLabel(self.footer_frame, text="Hiển thị 0 trong số 0 bài báo", font=ctk.CTkFont(size=12))
        self.showing_lbl.pack(side="left", padx=10)
        
        self.export_xls_btn = ctk.CTkButton(
            self.footer_frame, 
            text="🟢 Xuất Excel (.xlsx)", 
            fg_color="#27ae60", 
            hover_color="#219653", 
            command=lambda: self.export_data("excel")
        )
        self.export_xls_btn.pack(side="right", padx=5)
        
        self.export_csv_btn = ctk.CTkButton(
            self.footer_frame, 
            text="🔵 Xuất CSV (.csv)", 
            fg_color="#2980b9", 
            hover_color="#1f6696", 
            command=lambda: self.export_data("csv")
        )
        self.export_csv_btn.pack(side="right", padx=5)

    def setup_json_tab(self):
        tab = self.main_tabview.tab("Xem trước JSON thô")
        tab.grid_rowconfigure(1, weight=1)
        tab.grid_columnconfigure(0, weight=1)
        
        hdr_frame = ctk.CTkFrame(tab, fg_color="transparent")
        hdr_frame.grid(row=0, column=0, sticky="ew", pady=(5, 10))
        
        ctk.CTkLabel(
            hdr_frame, 
            text="Dữ liệu JSON thô thu được từ Chức năng cào Google Scholar (kèm theo phân hạng đa kênh):", 
            font=ctk.CTkFont(size=12, weight="bold")
        ).pack(side="left", padx=10)
        
        self.download_json_btn = ctk.CTkButton(
            hdr_frame, 
            text="💾 Tải tệp JSON (.json)", 
            fg_color="#9b59b6", 
            hover_color="#8e44ad",
            font=ctk.CTkFont(weight="bold"),
            command=self.download_json
        )
        self.download_json_btn.pack(side="right", padx=10)
        
        self.json_preview_textbox = ctk.CTkTextbox(tab, font=("Courier New", 12), wrap="none")
        self.json_preview_textbox.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)
        self.json_preview_textbox.insert("1.0", "{\n  \"message\": \"Chưa có dữ liệu. Vui lòng thực hiện cào dữ liệu ở Chức năng 1 (Sidebar trái).\"\n}")
        self.json_preview_textbox.configure(state="disabled")

    def setup_stats_tab(self):
        tab = self.main_tabview.tab("Thống kê & Phân tích")
        
        tab.grid_rowconfigure(1, weight=1)
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_columnconfigure(1, weight=1)
        
        # --- CARDS PANEL ---
        self.cards_frame = ctk.CTkFrame(tab, fg_color="transparent")
        self.cards_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(5, 15))
        self.cards_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)
        
        # Card 1: Total Publications
        self.card1 = ctk.CTkFrame(self.cards_frame, height=90, fg_color="#2c3e50")
        self.card1.grid(row=0, column=0, padx=10, pady=5, sticky="ew")
        self.card1.grid_propagate(False)
        ctk.CTkLabel(self.card1, text="TỔNG SỐ BÀI BÁO", font=ctk.CTkFont(size=10, weight="bold"), text_color="#bdc3c7").pack(pady=(12, 0))
        self.stat_total_papers = ctk.CTkLabel(self.card1, text="0", font=ctk.CTkFont(size=26, weight="bold"))
        self.stat_total_papers.pack()
        
        # Card 2: Total Citations
        self.card2 = ctk.CTkFrame(self.cards_frame, height=90, fg_color="#16a085")
        self.card2.grid(row=0, column=1, padx=10, pady=5, sticky="ew")
        self.card2.grid_propagate(False)
        ctk.CTkLabel(self.card2, text="TỔNG SỐ TRÍCH DẪN", font=ctk.CTkFont(size=10, weight="bold"), text_color="#d5f5e3").pack(pady=(12, 0))
        self.stat_total_citations = ctk.CTkLabel(self.card2, text="0", font=ctk.CTkFont(size=26, weight="bold"))
        self.stat_total_citations.pack()
        
        # Card 3: h-index
        self.card3 = ctk.CTkFrame(self.cards_frame, height=90, fg_color="#8e44ad")
        self.card3.grid(row=0, column=2, padx=10, pady=5, sticky="ew")
        self.card3.grid_propagate(False)
        ctk.CTkLabel(self.card3, text="CHỈ SỐ H-INDEX (LỌC)", font=ctk.CTkFont(size=10, weight="bold"), text_color="#ebdef0").pack(pady=(12, 0))
        self.stat_h_index = ctk.CTkLabel(self.card3, text="0", font=ctk.CTkFont(size=26, weight="bold"))
        self.stat_h_index.pack()
        
        # Card 4: High Rankings
        self.card4 = ctk.CTkFrame(self.cards_frame, height=90, fg_color="#d35400")
        self.card4.grid(row=0, column=3, padx=10, pady=5, sticky="ew")
        self.card4.grid_propagate(False)
        self.card4_lbl = ctk.CTkLabel(self.card4, text="HẠNG CAO (Q1 / A* / A)", font=ctk.CTkFont(size=10, weight="bold"), text_color="#fdebd0")
        self.card4_lbl.pack(pady=(12, 0))
        self.stat_high_ranked = ctk.CTkLabel(self.card4, text="0", font=ctk.CTkFont(size=26, weight="bold"))
        self.stat_high_ranked.pack()
        
        # --- CHARTS CANVAS PANEL ---
        # Canvas 1: Ranks distribution
        self.rank_chart_frame = ctk.CTkFrame(tab)
        self.rank_chart_frame.grid(row=1, column=0, padx=10, pady=5, sticky="nsew")
        self.rank_canvas = tk.Canvas(self.rank_chart_frame, bg="#1a1c1d", highlightthickness=0)
        self.rank_canvas.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Canvas 2: Years distribution
        self.year_chart_frame = ctk.CTkFrame(tab)
        self.year_chart_frame.grid(row=1, column=1, padx=10, pady=5, sticky="nsew")
        self.year_canvas = tk.Canvas(self.year_chart_frame, bg="#1a1c1d", highlightthickness=0)
        self.year_canvas.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.rank_canvas.bind("<Configure>", lambda event: self.draw_rank_chart())
        self.year_canvas.bind("<Configure>", lambda event: self.draw_year_chart())

    def setup_settings_tab(self):
        tab = self.main_tabview.tab("Cấu hình hệ thống")
        
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(2, weight=1)
        
        # --- SCRAPER PARAMETERS ---
        self.scrape_settings_frame = ctk.CTkFrame(tab)
        self.scrape_settings_frame.grid(row=0, column=0, padx=20, pady=10, sticky="ew")
        
        ctk.CTkLabel(self.scrape_settings_frame, text="🛰️ Cấu hình Yêu cầu & Tránh bị chặn", font=ctk.CTkFont(size=15, weight="bold")).grid(row=0, column=0, columnspan=2, padx=20, pady=10, sticky="w")
        
        ctk.CTkLabel(self.scrape_settings_frame, text="Thời gian chờ giữa các request (giây):").grid(row=1, column=0, padx=20, pady=5, sticky="w")
        self.sleep_entry = ctk.CTkEntry(self.scrape_settings_frame, textvariable=self.sleep_time_var, width=100)
        self.sleep_entry.grid(row=1, column=1, padx=20, pady=5, sticky="w")
        
        ctk.CTkLabel(self.scrape_settings_frame, text="Số lần thử lại khi lỗi HTTP:").grid(row=2, column=0, padx=20, pady=5, sticky="w")
        self.retries_entry = ctk.CTkEntry(self.scrape_settings_frame, textvariable=self.retries_var, width=100)
        self.retries_entry.grid(row=2, column=1, padx=20, pady=5, sticky="w")
        
        # --- PROXY CONFIGURATION ---
        self.proxy_settings_frame = ctk.CTkFrame(tab)
        self.proxy_settings_frame.grid(row=1, column=0, padx=20, pady=10, sticky="ew")
        
        ctk.CTkLabel(self.proxy_settings_frame, text="🌐 Cấu hình Proxy (Độ tin cậy cao)", font=ctk.CTkFont(size=15, weight="bold")).grid(row=0, column=0, columnspan=2, padx=20, pady=10, sticky="w")
        
        ctk.CTkLabel(self.proxy_settings_frame, text="Loại Proxy:").grid(row=1, column=0, padx=20, pady=5, sticky="w")
        self.proxy_combo = ctk.CTkOptionMenu(
            self.proxy_settings_frame, 
            values=["None", "Free Proxies", "ScraperAPI"], 
            variable=self.proxy_type_var,
            width=150,
            command=self.on_proxy_change
        )
        self.proxy_combo.grid(row=1, column=1, padx=20, pady=5, sticky="w")
        
        self.key_lbl = ctk.CTkLabel(self.proxy_settings_frame, text="ScraperAPI Key:")
        self.key_lbl.grid(row=2, column=0, padx=20, pady=5, sticky="w")
        self.key_entry = ctk.CTkEntry(self.proxy_settings_frame, textvariable=self.scraper_api_key_var, width=280, placeholder_text="Nhập ScraperAPI key...")
        self.key_entry.grid(row=2, column=1, padx=20, pady=5, sticky="w")
        self.key_entry.configure(state="disabled")

    def on_proxy_change(self, value):
        if value == "ScraperAPI":
            self.key_entry.configure(state="normal")
        else:
            self.key_entry.configure(state="disabled")

    def on_match_switch_toggled(self):
        enabled = self.enable_matching_var.get()
        if enabled:
            self.filter_rank_combo.configure(state="normal")
            self.log("Đã bật tính năng đối chiếu xếp hạng.")
        else:
            self.filter_rank_combo.configure(state="disabled")
            self.rank_filter_var.set("Tất cả hạng")
            self.log("Đã tắt tính năng đối chiếu xếp hạng.")
            
        if self.all_scraped_data:
            self.apply_filters()

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted_msg = f"[{timestamp}] {message}"
        print(formatted_msg)
        self.status_lbl.configure(text=f"Trạng thái: {message[:35]}...")

    def update_progress(self, val, status_text=None):
        self.progress_bar.set(val)
        if status_text:
            self.status_lbl.configure(text=f"Trạng thái: {status_text}")

    def load_databases(self):
        """Loads the extension consolidated databases (Names and Acronyms) in background."""
        self.log("Đang nạp cơ sở dữ liệu từ extension...")
        
        base_dir = os.path.dirname(os.path.abspath(__file__))
        data_dir = os.path.join(base_dir, "Rapid-Journal-Quality-Check-main", "data")
        
        success, msg = self.matcher.load_data(data_dir)
        self.log(msg)
        
        if success:
            names_count = self.matcher.names_str.count("X_X")
            acro_count = self.matcher.acro_str.count("X_X")
            
            self.db_status_names_lbl.configure(
                text=f"✓ Đã nạp {names_count:,} Tạp chí (SJR, AJG, ABDC...)",
                text_color="#2ecc71"
            )
            self.db_status_acro_lbl.configure(
                text=f"✓ Đã nạp {acro_count:,} Hội nghị (CORE, CCF...)",
                text_color="#2ecc71"
            )
            self.status_lbl.configure(text="Trạng thái: Đã nạp CSDL tự động", text_color="#2ecc71")
        else:
            self.db_status_names_lbl.configure(
                text="✗ Lỗi nạp dữ liệu Tạp chí",
                text_color="#e74c3c"
            )
            self.db_status_acro_lbl.configure(
                text="✗ Lỗi nạp dữ liệu Hội nghị",
                text_color="#e74c3c"
            )
            self.status_lbl.configure(text="Trạng thái: Lỗi tải DB", text_color="#e74c3c")
            messagebox.showwarning("Cơ sở dữ liệu", f"Không tải được dữ liệu tự động:\n{msg}")

    def show_selection_dialog(self, candidates):
        dialog = ctk.CTkToplevel(self)
        dialog.title("Lựa chọn Hồ sơ Tác giả")
        dialog.geometry("620x450")
        dialog.grab_set()
        dialog.resizable(False, False)
        
        dialog.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_y() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")
        
        ctk.CTkLabel(
            dialog, 
            text="Phát hiện nhiều tài khoản trùng tên. Vui lòng chọn hồ sơ:", 
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(pady=15)
        
        frame = ctk.CTkScrollableFrame(dialog, width=560, height=280)
        frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        def select_author(idx):
            self.selected_candidate_idx = idx
            dialog.destroy()
            self.choice_event.set()
            
        def cancel_search():
            self.selected_candidate_idx = -1
            dialog.destroy()
            self.choice_event.set()
            
        dialog.protocol("WM_DELETE_WINDOW", cancel_search)
        
        for idx, author in enumerate(candidates):
            name = author.get('name', 'Không rõ')
            aff = author.get('affiliation', 'Không có thông tin tổ chức')
            citations = author.get('citedby', 0)
            interests = ", ".join(author.get('interests', []))
            
            info = f"👤 {name} (Tổng trích dẫn: {citations})\n🏢 {aff}\n🏷️ Lĩnh vực: {interests[:60]}"
            
            btn = ctk.CTkButton(
                frame, 
                text=info, 
                anchor="w", 
                justify="left",
                height=75,
                font=ctk.CTkFont(size=12),
                command=lambda i=idx: select_author(i)
            )
            btn.pack(pady=5, fill="x", padx=10)
            
        cancel_btn = ctk.CTkButton(dialog, text="Hủy tìm kiếm", fg_color="#c0392b", hover_color="#e74c3c", command=cancel_search)
        cancel_btn.pack(pady=15)

    def start_scraping(self):
        input_text = self.input_entry.get().strip()
        if not input_text:
            messagebox.showerror("Lỗi", "Vui lòng nhập Link hồ sơ, ID hoặc Tên tác giả Google Scholar.")
            return
            
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.stop_requested = False
        self.update_progress(0.02, "Đang khởi tạo trình cào dữ liệu...")
        
        max_publications = self.limit_combo.get()
        deep_mode = (self.mode_switch.get() == "deep")
        
        self.scraping_thread = threading.Thread(
            target=self.run_scraping_worker,
            args=(input_text, max_publications, deep_mode)
        )
        self.scraping_thread.daemon = True
        self.scraping_thread.start()

    def stop_scraping(self):
        self.stop_requested = True
        self.choice_event.set()
        self.log("Đang yêu cầu dừng tiến trình cào...")
        self.stop_btn.configure(state="disabled")

    def run_scraping_worker(self, input_text, max_publications, deep_mode):
        try:
            pg = None
            proxy_type = self.proxy_type_var.get()
            if proxy_type == "Free Proxies":
                self.log("Đang dò tìm Free Proxies. Có thể mất chút thời gian...")
                pg = ProxyGenerator()
                pg.FreeProxies()
                scholarly.use_proxy(pg)
            elif proxy_type == "ScraperAPI":
                api_key = self.scraper_api_key_var.get().strip()
                if not api_key:
                    self.log("Key ScraperAPI trống! Tiến hành cào trực tiếp...")
                    scholarly.use_proxy(None)
                else:
                    self.log("Cấu hình ScraperAPI...")
                    pg = ProxyGenerator()
                    pg.ScraperAPI(api_key)
                    scholarly.use_proxy(pg)
            else:
                self.log("Cào trực tiếp không dùng Proxy...")
                scholarly.use_proxy(None)
                
            try:
                scholarly.set_retries(int(self.retries_var.get()))
            except ValueError:
                scholarly.set_retries(2)
                
            author_id, is_id = extract_author_id(input_text)
            author = None
            
            if is_id:
                self.log(f"Đang lấy hồ sơ tác giả bằng ID: {author_id}")
                author = scholarly.search_author_id(author_id)
            else:
                self.log(f"Đang tìm kiếm hồ sơ tác giả theo tên: {input_text}")
                search_query = scholarly.search_author(input_text)
                
                candidates = []
                for _ in range(5):
                    try:
                        candidates.append(next(search_query))
                    except StopIteration:
                        break
                        
                if not candidates:
                    raise Exception(f"Không tìm thấy hồ sơ nào khớp với tên '{input_text}'.")
                    
                if len(candidates) > 1:
                    self.choice_event.clear()
                    self.selected_candidate_idx = -1
                    self.after(0, lambda: self.show_selection_dialog(candidates))
                    self.choice_event.wait()
                    
                    if self.selected_candidate_idx == -1:
                        raise Exception("Đã hủy cào. Không chọn hồ sơ tác giả.")
                        
                    author = candidates[self.selected_candidate_idx]
                else:
                    author = candidates[0]
            
            self.log(f"Đang lấy danh sách bài báo của tác giả: {author['name']}...")
            limit = 0 if max_publications == "Unlimited" else int(max_publications)
            
            author = scholarly.fill(author, sections=['basics', 'indices', 'publications'], publication_limit=limit)
            
            pubs = author.get('publications', [])
            total_pubs = len(pubs)
            self.log(f"Tải thành công danh sách hồ sơ. Tìm thấy {total_pubs} bài báo.")
            
            scraped_data = []
            
            for idx, pub in enumerate(pubs):
                if self.stop_requested:
                    self.log("Tiến trình bị dừng bởi người dùng.")
                    break
                    
                title = pub['bib'].get('title', 'Không rõ tiêu đề')
                authors = pub['bib'].get('author', '')
                if not authors:
                    authors = pub['bib'].get('citation', '')
                    
                year = pub['bib'].get('pub_year', 'Không rõ')
                num_citations = pub.get('num_citations', 0)
                
                venue_raw = ""
                if deep_mode:
                    self.log(f"[{idx+1}/{total_pubs}] Đang lấy chi tiết: {title[:25]}...")
                    try:
                        pub = scholarly.fill(pub)
                        journal = pub['bib'].get('journal', '')
                        conf = pub['bib'].get('conference', '')
                        venue_raw = journal if journal else conf
                    except Exception as e:
                        self.log(f"Lỗi lấy chi tiết '{title[:15]}': {str(e)}")
                        
                    if not venue_raw:
                        venue_raw = extract_venue(pub['bib'].get('citation', ''))
                        
                    try:
                        sleep_time = float(self.sleep_time_var.get())
                        time.sleep(sleep_time)
                    except ValueError:
                        time.sleep(1.5)
                else:
                    citation_str = pub['bib'].get('citation', '')
                    venue_raw = extract_venue(citation_str)
                    
                if not venue_raw:
                    venue_raw = "Tạp chí/Hội nghị chưa xác định"
                    
                # Match to Database to retrieve all available ranks (multi-channel)
                ranks = self.matcher.match_venue(venue_raw)
                
                scraped_data.append({
                    'title': title,
                    'authors': authors,
                    'venue': venue_raw,
                    'year': year,
                    'citations': num_citations,
                    'ranks': ranks
                })
                
                self.after(0, lambda i=idx+1, t=total_pubs: self.update_progress(i/t, f"Đang xử lý: {i}/{t} bài báo"))
            
            self.after(0, lambda: self.on_scraping_finished(scraped_data, author))
            
        except Exception as e:
            self.after(0, lambda err=str(e): self.on_scraping_error(err))

    def on_scraping_finished(self, scraped_data, author_info):
        self.all_scraped_data = scraped_data
        self.current_author_info = author_info
        
        self.run_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.progress_bar.set(1.0)
        self.status_lbl.configure(text="Trạng thái: Hoàn tất cào dữ liệu!", text_color="#2ecc71")
        
        json_output = {
            "author": {
                "name": author_info.get("name", "Unknown"),
                "scholar_id": author_info.get("scholar_id", ""),
                "affiliation": author_info.get("affiliation", ""),
                "citedby": author_info.get("citedby", 0),
                "hindex": author_info.get("hindex", 0),
                "i10index": author_info.get("i10index", 0),
                "interests": author_info.get("interests", [])
            },
            "publications": scraped_data
        }
        
        self.scraped_json_str = json.dumps(json_output, indent=4, ensure_ascii=False)
        self.json_preview_textbox.configure(state="normal")
        self.json_preview_textbox.delete("1.0", tk.END)
        self.json_preview_textbox.insert("1.0", self.scraped_json_str)
        self.json_preview_textbox.configure(state="disabled")
        
        self.clear_filters()
        
        messagebox.showinfo("Hoàn tất", f"Đã cào toàn bộ {len(scraped_data)} bài báo của tác giả {author_info.get('name', 'Tác giả')}.")

    def on_scraping_error(self, error_msg):
        self.run_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.progress_bar.set(0)
        self.status_lbl.configure(text="Trạng thái: Lỗi cào dữ liệu", text_color="#e74c3c")
        self.log(f"Lỗi: {error_msg}")
        messagebox.showerror("Lỗi hệ thống", f"Xảy ra lỗi trong quá trình thu thập:\n{error_msg}\n\nMẹo: Google Scholar chặn IP? Hãy kích hoạt Proxy trong cài đặt.")

    def display_publications(self, data_list):
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        matching_enabled = self.enable_matching_var.get()
        
        for idx, item in enumerate(data_list):
            ranks = item.get('ranks', {})
            
            if matching_enabled and ranks:
                # Format combined rank badges string
                rank_parts = []
                if 'SJR_Q' in ranks:
                    rank_parts.append(f"SJR: {ranks['SJR_Q']}")
                if 'CORE_Conf' in ranks:
                    rank_parts.append(f"CORE: {ranks['CORE_Conf']}")
                elif 'CORE' in ranks:
                    rank_parts.append(f"CORE: {ranks['CORE']}")
                if 'CCF' in ranks:
                    rank_parts.append(f"CCF: {ranks['CCF']}")
                if 'ABDC' in ranks:
                    rank_parts.append(f"ABDC: {ranks['ABDC']}")
                
                display_rank = " | ".join(rank_parts) if rank_parts else "Unranked"
                
                matched_by = ranks.get('MatchedBy', '')
                matched_title = ranks.get('MatchedTitle', '')
                display_reason = f"{matched_by} ({matched_title})" if matched_title else matched_by
            else:
                display_rank = "N/A"
                display_reason = "Đối chiếu đang tắt" if not matching_enabled else "Không khớp rank"
                
            self.tree.insert(
                "", 
                "end", 
                values=(
                    item['title'],
                    item['authors'],
                    item['venue'],
                    item['year'],
                    item['citations'],
                    display_rank,
                    display_reason
                )
            )
            
        self.showing_lbl.configure(text=f"Đang hiển thị {len(data_list)} trong số {len(self.all_scraped_data)} bài báo đã cào")
        self.calculate_and_draw_stats(data_list)

    def apply_filters(self):
        if not self.all_scraped_data:
            return
            
        search_q = self.search_filter_var.get().strip().lower()
        
        try:
            min_year = int(self.min_year_var.get().strip()) if self.min_year_var.get().strip() else None
        except ValueError:
            min_year = None
            
        try:
            max_year = int(self.max_year_var.get().strip()) if self.max_year_var.get().strip() else None
        except ValueError:
            max_year = None
            
        selected_rank = self.rank_filter_var.get()
        selected_qty = self.qty_filter_var.get()
        matching_enabled = self.enable_matching_var.get()
        
        filtered_list = []
        for item in self.all_scraped_data:
            # 1. Keyword search (Title, Authors, Venue)
            if search_q:
                t_match = search_q in item['title'].lower()
                a_match = search_q in item['authors'].lower()
                v_match = search_q in item['venue'].lower()
                if not (t_match or a_match or v_match):
                    continue
            
            # 2. Publication year bounds
            year_str = str(item['year'])
            try:
                yr_match = re.search(r'\b(19|20)\d{2}\b', year_str)
                pub_yr = int(yr_match.group(0)) if yr_match else None
            except Exception:
                pub_yr = None
                
            if pub_yr is not None:
                if min_year is not None and pub_yr < min_year:
                    continue
                if max_year is not None and pub_yr > max_year:
                    continue
            elif min_year is not None or max_year is not None:
                continue
                
            # 3. Dynamic Rank Filtering
            if matching_enabled and selected_rank != "Tất cả hạng":
                ranks = item.get('ranks', {})
                has_rank = False
                
                if selected_rank in ["Q1", "Q2", "Q3", "Q4"]:
                    if ranks.get('SJR_Q') == selected_rank:
                        has_rank = True
                elif selected_rank in ["A*", "A", "B", "C"]:
                    if (ranks.get('CORE') == selected_rank or 
                        ranks.get('CORE_Conf') == selected_rank or 
                        ranks.get('CCF') == selected_rank):
                        has_rank = True
                elif selected_rank == "Unranked":
                    active_ranks = {k: v for k, v in ranks.items() if k not in ['MatchedBy', 'MatchedTitle']}
                    if not active_ranks:
                        has_rank = True
                        
                if not has_rank:
                    continue
                    
            filtered_list.append(item)
            
        # 4. Top N Citations limit
        if selected_qty != "Tất cả":
            try:
                limit_num = int(re.search(r'\d+', selected_qty).group(0))
                filtered_list = sorted(filtered_list, key=lambda x: int(x['citations']), reverse=True)
                filtered_list = filtered_list[:limit_num]
            except Exception as e:
                self.log(f"Lỗi lọc số lượng: {str(e)}")
                
        self.display_publications(filtered_list)

    def clear_filters(self):
        self.search_filter_var.set("")
        self.min_year_var.set("")
        self.max_year_var.set("")
        self.rank_filter_var.set("Tất cả hạng")
        self.qty_filter_var.set("Tất cả")
        self.apply_filters()

    def calculate_and_draw_stats(self, dataset):
        total_papers = len(dataset)
        total_citations = sum([int(item['citations']) for item in dataset])
        
        citations_list = sorted([int(item['citations']) for item in dataset], reverse=True)
        h_index = 0
        for idx, val in enumerate(citations_list):
            if val >= idx + 1:
                h_index = idx + 1
            else:
                break
                
        matching_enabled = self.enable_matching_var.get()
        if matching_enabled:
            high_ranked_count = sum([
                1 for item in dataset 
                if item.get('ranks', {}).get('SJR_Q') == "Q1" or 
                item.get('ranks', {}).get('CORE_Conf') in ["A*", "A"] or 
                item.get('ranks', {}).get('CORE') in ["A*", "A"] or 
                item.get('ranks', {}).get('CCF') in ["A", "B"]
            ])
            self.stat_high_ranked.configure(text=str(high_ranked_count))
            self.card4_lbl.configure(text="HẠNG CAO (Q1 / A* / A)")
        else:
            self.stat_high_ranked.configure(text="N/A")
            self.card4_lbl.configure(text="ĐỐI CHIẾU ĐANG TẮT")
        
        self.stat_total_papers.configure(text=str(total_papers))
        self.stat_total_citations.configure(text=f"{total_citations:,}")
        self.stat_h_index.configure(text=str(h_index))
        
        self.draw_rank_chart()
        self.draw_year_chart()

    def get_rank_distribution_data(self):
        if not self.all_scraped_data or not self.enable_matching_var.get():
            return {}
            
        ranks = []
        for item in self.tree.get_children():
            # Extract ranks shown in table cell values
            val = str(self.tree.item(item)['values'][5])
            if val and val != "N/A" and val != "Unranked":
                # Splitting combined rank string 'SJR: Q1 | CORE: A* | CCF: A'
                parts = [p.split(":")[1].strip() for p in val.split("|") if ":" in p]
                ranks.extend(parts)
                
        if not ranks:
            return {}
            
        distribution = {"Q1": 0, "Q2": 0, "Q3": 0, "Q4": 0, "A*": 0, "A": 0, "B": 0, "C": 0}
        for r in ranks:
            if r in distribution:
                distribution[r] += 1
                
        return {k: v for k, v in distribution.items() if v > 0}

    def get_year_distribution_data(self):
        years_list = []
        for item in self.tree.get_children():
            y = str(self.tree.item(item)['values'][3])
            match = re.search(r'\b(19|20)\d{2}\b', y)
            if match:
                years_list.append(int(match.group(0)))
                
        if not years_list:
            return {}
            
        min_y = min(years_list)
        max_y = max(years_list)
        
        dist = {y: 0 for y in range(min_y, max_y + 1)}
        for y in years_list:
            dist[y] += 1
            
        return dist

    def draw_rank_chart(self):
        enabled = self.enable_matching_var.get()
        if enabled:
            data = self.get_rank_distribution_data()
            self.draw_bar_chart(self.rank_canvas, data, "Phân phối Xếp hạng Bài báo", "#d35400")
        else:
            self.rank_canvas.delete("all")
            w = self.rank_canvas.winfo_width()
            h = self.rank_canvas.winfo_height()
            self.rank_canvas.create_text(w/2, h/2, text="Đang tắt tính năng đối chiếu xếp hạng", fill="gray", font=("Arial", 11))

    def draw_year_chart(self):
        data = self.get_year_distribution_data()
        self.draw_bar_chart(self.year_canvas, data, "Số lượng bài báo theo Năm", "#2980b9")

    def draw_bar_chart(self, canvas, data, title, bar_color):
        canvas.delete("all")
        
        w = canvas.winfo_width()
        h = canvas.winfo_height()
        
        if w < 50 or h < 50:
            return
            
        canvas.create_text(w/2, 20, text=title, fill="white", font=("Arial", 12, "bold"), anchor="n")
        
        if not data:
            canvas.create_text(w/2, h/2, text="Không có dữ liệu hiển thị", fill="gray", font=("Arial", 11))
            return
            
        keys = list(data.keys())
        values = list(data.values())
        max_val = max(values) if values else 1
        if max_val == 0:
            max_val = 1
            
        num_items = len(keys)
        padding_x = 40
        padding_y_top = 50
        padding_y_bottom = 35
        
        chart_w = w - (2 * padding_x)
        chart_h = h - padding_y_top - padding_y_bottom
        
        bar_w = (chart_w / num_items) * 0.65
        spacing = (chart_w / num_items) * 0.35
        
        # Baseline
        canvas.create_line(padding_x, h - padding_y_bottom, w - padding_x, h - padding_y_bottom, fill="#4f5254", width=1)
        
        for idx, (k, v) in enumerate(zip(keys, values)):
            x_left = padding_x + (idx * (bar_w + spacing)) + (spacing / 2)
            x_right = x_left + bar_w
            
            bar_height = (v / max_val) * chart_h
            y_top = h - padding_y_bottom - bar_height
            y_bottom = h - padding_y_bottom
            
            if bar_height > 0:
                canvas.create_rectangle(x_left, y_top, x_right, y_bottom, fill=bar_color, outline="", width=0)
                canvas.create_text((x_left + x_right)/2, y_top - 10, text=str(v), fill="#eaeaea", font=("Arial", 9, "bold"))
                
            canvas.create_text((x_left + x_right)/2, y_bottom + 12, text=str(k), fill="#95a5a6", font=("Arial", 9))

    def download_json(self):
        if not self.scraped_json_str:
            messagebox.showwarning("Cảnh báo", "Không có dữ liệu JSON thô. Vui lòng thực hiện cào ở Chức năng 1 trước.")
            return
            
        author_name = self.current_author_info.get("name", "Scholar")
        author_clean = re.sub(r'[^a-zA-Z0-9]', '_', author_name)
        
        filename = filedialog.asksaveasfilename(
            title="Tải xuống tệp JSON thô",
            initialfile=f"{author_clean}_raw_data.json",
            filetypes=[("JSON Files", "*.json")],
            defaultextension=".json"
        )
        if filename:
            try:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(self.scraped_json_str)
                self.log(f"Đã tải xuống tệp JSON thô: {filename}")
                messagebox.showinfo("Thành công", "Đã tải xuống tệp JSON thô thành công!")
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu tệp JSON:\n{str(e)}")

    def export_data(self, file_type):
        rows = self.tree.get_children()
        if not rows:
            messagebox.showwarning("Xuất báo cáo", "Không có dữ liệu bài báo hiển thị trong bảng để xuất file.")
            return
            
        export_list = []
        for r in rows:
            values = self.tree.item(r)['values']
            export_list.append({
                "Tên bài báo": values[0],
                "Tác giả": values[1],
                "Tạp chí/Hội nghị": values[2],
                "Năm": values[3],
                "Số trích dẫn": values[4],
                "Hạng (Badge)": values[5],
                "Chi tiết đối chiếu": values[6]
            })
            
        df = pd.DataFrame(export_list)
        
        author_name = self.current_author_info.get("name", "Scholar")
        author_clean = re.sub(r'[^a-zA-Z0-9]', '_', author_name)
        
        if file_type == "excel":
            filename = filedialog.asksaveasfilename(
                title="Xuất báo cáo sang Excel",
                initialfile=f"{author_clean}_bai_bao_da_loc.xlsx",
                filetypes=[("Excel Files", "*.xlsx")],
                defaultextension=".xlsx"
            )
            if filename:
                try:
                    df.to_excel(filename, index=False, engine='openpyxl')
                    self.log(f"Xuất file thành công: {filename}")
                    messagebox.showinfo("Thành công", "Đã xuất file Excel bài báo thành công!")
                except Exception as e:
                    messagebox.showerror("Lỗi", f"Không thể lưu file Excel:\n{str(e)}")
        else:
            filename = filedialog.asksaveasfilename(
                title="Xuất báo cáo sang CSV",
                initialfile=f"{author_clean}_bai_bao_da_loc.csv",
                filetypes=[("CSV Files", "*.csv")],
                defaultextension=".csv"
            )
            if filename:
                try:
                    df.to_csv(filename, index=False, encoding='utf-8-sig')
                    self.log(f"Xuất file thành công: {filename}")
                    messagebox.showinfo("Thành công", "Đã xuất file CSV bài báo thành công!")
                except Exception as e:
                    messagebox.showerror("Lỗi", f"Không thể lưu file CSV:\n{str(e)}")


if __name__ == "__main__":
    app = ScholarScraperApp()
    app.mainloop()
