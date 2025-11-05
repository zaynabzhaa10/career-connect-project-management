import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import networkx as nx
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.patches as patches
from collections import deque, defaultdict
import os
import io
# Pastikan Anda telah menginstal ttkthemes: pip install ttkthemes
from ttkthemes import ThemedTk 

# --- Konstanta Warna untuk Estetika ---
COLOR_PRIMARY = "#005A9E"  # Biru Gelap
COLOR_ACCENT = "#D83B01"   # Merah Terang (untuk Kritis)
COLOR_BACKGROUND = "#F0F0F0" # Abu-abu terang untuk latar belakang umum
COLOR_FRAME_BG = "white"   # Putih untuk frame utama

class ProjectSchedulerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CareerConnect Manajemen Proyek")
        
        self.root.geometry("1400x800")
        self.root.minsize(1024, 640)
        self.root.configure(bg=COLOR_BACKGROUND)

        self.setup_styles()
        self.editing_mode = False
        self.original_activity_name = None

        self.activities_df = pd.DataFrame(columns=['Nama Kegiatan', 'Durasi', 'Dependensi'])

        # --- Penataan Letak Utama ---
        self.main_pane = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        self.main_pane.pack(fill=tk.BOTH, expand=True, padx=15, pady=15) # Padding utama

        self.input_frame = ttk.Frame(self.main_pane, width=400, style="White.TFrame") # Frame Input
        self.main_pane.add(self.input_frame, weight=1)
        self.create_input_widgets()

        self.output_frame = ttk.Frame(self.main_pane, style="White.TFrame") # Frame Output
        self.main_pane.add(self.output_frame, weight=3)
        self.create_output_widgets()
        
        self.update_activity_table()

    def setup_styles(self):
        self.style = ttk.Style()
        FONT_BASE = ("Segoe UI", 10)
        FONT_BOLD = ("Segoe UI", 10, "bold")
        FONT_HEADING = ("Segoe UI", 11, "bold")

        self.style.configure("TLabel", font=FONT_BASE, background=COLOR_FRAME_BG)
        self.style.configure("Bold.TLabel", font=FONT_BOLD, background=COLOR_FRAME_BG)
        self.style.configure("TButton", font=FONT_BASE, padding=[10, 5])
        self.style.configure("Treeview.Heading", font=FONT_HEADING, background=COLOR_PRIMARY, foreground="white")
        self.style.configure("TLabelframe.Label", font=FONT_HEADING, foreground=COLOR_PRIMARY)
        self.style.configure("TLabelframe", background=COLOR_FRAME_BG)
        self.style.configure("White.TFrame", background=COLOR_FRAME_BG)
        self.style.configure("TNotebook.Tab", padding=[15, 5])
        
        self.style.map('Treeview', background=[('selected', '#B4D7FF')])
        self.style.configure('Custom.Treeview', rowheight=25)
        self.style.map('Custom.Treeview', background=[('selected', COLOR_PRIMARY)])


    def create_input_widgets(self):
        self.input_frame.columnconfigure(0, weight=1)
        
        # --- Frame Input Data Kegiatan ---
        input_data_frame = ttk.LabelFrame(self.input_frame, text="✏️ Input Data Kegiatan", style="TLabelframe")
        input_data_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=5)
        input_data_frame.columnconfigure(1, weight=1)

        ttk.Label(input_data_frame, text="Nama Kegiatan:").grid(row=0, column=0, padx=10, pady=5, sticky=tk.W)
        self.name_entry = ttk.Entry(input_data_frame, font=("Segoe UI", 10))
        self.name_entry.grid(row=0, column=1, padx=10, pady=5, sticky=tk.EW)

        ttk.Label(input_data_frame, text="Durasi (hari):").grid(row=1, column=0, padx=10, pady=5, sticky=tk.W)
        self.duration_entry = ttk.Entry(input_data_frame, font=("Segoe UI", 10))
        self.duration_entry.grid(row=1, column=1, padx=10, pady=5, sticky=tk.EW)

        ttk.Label(input_data_frame, text="Dependensi (dipisahkan koma):").grid(row=2, column=0, padx=10, pady=5, sticky=tk.W)
        self.deps_entry = ttk.Entry(input_data_frame, font=("Segoe UI", 10))
        self.deps_entry.grid(row=2, column=1, padx=10, pady=5, sticky=tk.EW)

        # --- Button Frame (Aksi Input) ---
        self.button_frame = ttk.Frame(input_data_frame, style="White.TFrame")
        self.button_frame.grid(row=3, column=0, columnspan=2, pady=10, padx=10, sticky=tk.EW)
        self.button_frame.columnconfigure([0, 1, 2, 3], weight=1)
        self.create_standard_buttons()
        
        # --- Frame Aksi File ---
        file_frame = ttk.LabelFrame(self.input_frame, text="📁 Aksi File", style="TLabelframe")
        file_frame.grid(row=1, column=0, sticky="ew", padx=5, pady=10)
        file_frame.columnconfigure([0, 1], weight=1)
        
        ttk.Button(file_frame, text="Impor dari Excel", command=self.import_from_excel).grid(row=0, column=0, sticky="ew", padx=10, pady=8, ipady=4)
        ttk.Button(file_frame, text="Ekspor Hasil ke Excel", command=self.export_results).grid(row=0, column=1, sticky="ew", padx=10, pady=8, ipady=4)

        # --- Frame Pengolahan Proyek ---
        process_frame = ttk.LabelFrame(self.input_frame, text="⚙️ Pengolahan Proyek", style="TLabelframe")
        process_frame.grid(row=2, column=0, sticky="ew", padx=5, pady=10)
        process_frame.columnconfigure(0, weight=1)

        # Tombol utama yang menonjol
        self.run_button = tk.Button(process_frame, text="HITUNG & BUAT DIAGRAM", 
                                    font=("Segoe UI", 11, "bold"), fg="white", bg=COLOR_ACCENT,
                                    activebackground="#9e2a00", activeforeground="white",
                                    command=self.run_analysis, relief="flat", borderwidth=0)
        self.run_button.grid(sticky="ew", padx=10, pady=10, ipady=10)

    def create_standard_buttons(self):
        for widget in self.button_frame.winfo_children():
            widget.destroy()
        
        ttk.Button(self.button_frame, text="➕ Tambah", command=self.add_or_update_activity).grid(row=0, column=0, padx=3, sticky="ew")
        ttk.Button(self.button_frame, text="📝 Edit", command=self.edit_selected_activity).grid(row=0, column=1, padx=3, sticky="ew")
        ttk.Button(self.button_frame, text="❌ Hapus", command=self.delete_selected_activity).grid(row=0, column=2, padx=3, sticky="ew")
        ttk.Button(self.button_frame, text="🗑️ Bersihkan", command=self.clear_all_activities).grid(row=0, column=3, padx=3, sticky="ew")

    def create_edit_buttons(self):
        for widget in self.button_frame.winfo_children():
            widget.destroy()

        save_button = tk.Button(self.button_frame, text="✅ Simpan Perubahan",
                                font=("Segoe UI", 10, "bold"), fg="white", bg=COLOR_PRIMARY,
                                activebackground="#004578", activeforeground="white",
                                command=self.add_or_update_activity, relief="flat", borderwidth=0)
        save_button.grid(row=0, column=0, padx=(10, 5), sticky="ew", ipady=4)

        cancel_button = tk.Button(self.button_frame, text="🚫 Batal",
                                  font=("Segoe UI", 10), fg="black", bg="#E1E1E1",
                                  activebackground="#C8C8C8", activeforeground="black",
                                  command=self.exit_edit_mode, relief="flat", borderwidth=0)
        cancel_button.grid(row=0, column=1, padx=(5, 10), sticky="ew", ipady=4)
        
        self.button_frame.columnconfigure([0, 1], weight=1)

    def create_output_widgets(self):
        self.output_frame.columnconfigure(0, weight=1)
        self.output_frame.rowconfigure(0, weight=1) 
        self.output_frame.rowconfigure(1, weight=3)

        # --- Tabel Daftar Kegiatan ---
        table_frame = ttk.LabelFrame(self.output_frame, text="📋 Tabel Daftar Kegiatan", style="TLabelframe")
        table_frame.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, columns=('Nama', 'Durasi', 'Dependensi'), show='headings', style="Custom.Treeview")
        self.tree.heading('Nama', text='Nama Kegiatan')
        self.tree.heading('Durasi', text='Durasi (hari)')
        self.tree.heading('Dependensi', text='Dependensi')
        
        self.tree.column('Nama', width=250, stretch=True)
        self.tree.column('Durasi', width=80, anchor=tk.CENTER, stretch=False)
        self.tree.column('Dependensi', width=300, stretch=True)
        
        tree_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scrollbar.set)
        
        self.tree.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        tree_scrollbar.grid(row=0, column=1, sticky="ns", pady=5)

        # --- Notebook (Hasil Analisis) ---
        self.notebook = ttk.Notebook(self.output_frame)
        self.notebook.grid(row=1, column=0, sticky="nsew", padx=5, pady=10)
        
        self.cpm_tab = ttk.Frame(self.notebook, style="White.TFrame")
        self.network_tab = ttk.Frame(self.notebook, style="White.TFrame")
        self.gantt_tab = ttk.Frame(self.notebook, style="White.TFrame")

        self.notebook.add(self.cpm_tab, text=' 📊 Hasil Perhitungan CPM ')
        self.notebook.add(self.network_tab, text=' 🗺️ Network Diagram ')
        self.notebook.add(self.gantt_tab, text=' 📈 Gantt Chart ')

    def update_activity_table(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for _, row in self.activities_df.iterrows():
            self.tree.insert('', tk.END, values=list(row))
    
    def add_or_update_activity(self):
        name = self.name_entry.get().strip()
        duration_str = self.duration_entry.get().strip()
        deps = self.deps_entry.get().strip()
        if not name or not duration_str:
            messagebox.showerror("Error", "Nama kegiatan dan durasi tidak boleh kosong.")
            return
        try:
            duration = int(duration_str)
            if duration <= 0: raise ValueError
        except ValueError:
            messagebox.showerror("Error", "Durasi harus berupa angka positif.")
            return
            
        # Check if the activity name is valid (no commas allowed)
        if ',' in name:
            messagebox.showerror("Error", "Nama kegiatan tidak boleh mengandung koma.")
            return

        if self.editing_mode:
            if name != self.original_activity_name and name in self.activities_df['Nama Kegiatan'].values:
                messagebox.showerror("Error", f"Nama kegiatan '{name}' sudah ada.")
                return
            idx = self.activities_df.index[self.activities_df['Nama Kegiatan'] == self.original_activity_name].tolist()[0]
            self.activities_df.at[idx, 'Nama Kegiatan'] = name
            self.activities_df.at[idx, 'Durasi'] = duration
            self.activities_df.at[idx, 'Dependensi'] = deps
            self.exit_edit_mode()
        else:
            if name in self.activities_df['Nama Kegiatan'].values:
                messagebox.showerror("Error", f"Nama kegiatan '{name}' sudah ada.")
                return
            new_activity = {'Nama Kegiatan': name, 'Durasi': duration, 'Dependensi': deps}
            # Menggunakan pd.concat untuk menambahkan baris baru
            self.activities_df = pd.concat([self.activities_df, pd.DataFrame([new_activity])], ignore_index=True)
            
        self.update_activity_table()
        self.clear_entries()

    def edit_selected_activity(self):
        selected_items = self.tree.selection()
        if len(selected_items) != 1:
            messagebox.showerror("Error", "Pilih satu kegiatan saja untuk diedit.")
            return
        item_values = self.tree.item(selected_items[0], 'values')
        self.original_activity_name = item_values[0]
        self.clear_entries()
        self.name_entry.insert(0, item_values[0])
        self.duration_entry.insert(0, item_values[1])
        self.deps_entry.insert(0, item_values[2])
        self.enter_edit_mode()

    def enter_edit_mode(self):
        self.editing_mode = True
        self.create_edit_buttons()

    def exit_edit_mode(self):
        self.editing_mode = False
        self.original_activity_name = None
        self.clear_entries()
        self.create_standard_buttons()

    def delete_selected_activity(self):
        if self.editing_mode: self.exit_edit_mode()
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showinfo("Info", "Pilih kegiatan yang akan dihapus.")
            return
        confirm = messagebox.askyesno("Konfirmasi Hapus", f"Anda yakin ingin menghapus {len(selected_items)} kegiatan terpilih?")
        if confirm:
            for item in selected_items:
                item_values = self.tree.item(item, 'values')
                self.activities_df = self.activities_df[self.activities_df['Nama Kegiatan'] != item_values[0]]
            self.update_activity_table()

    def clear_entries(self):
        self.name_entry.delete(0, tk.END)
        self.duration_entry.delete(0, tk.END)
        self.deps_entry.delete(0, tk.END)

    def clear_all_activities(self):
        if self.editing_mode: self.exit_edit_mode()
        if messagebox.askyesno("Konfirmasi", "Anda yakin ingin menghapus semua kegiatan?"):
            self.activities_df = pd.DataFrame(columns=['Nama Kegiatan', 'Durasi', 'Dependensi'])
            self.update_activity_table()
            for tab in [self.cpm_tab, self.network_tab, self.gantt_tab]:
                for widget in tab.winfo_children():
                    widget.destroy()

    def import_from_excel(self):
        if self.editing_mode: self.exit_edit_mode()
        filepath = filedialog.askopenfilename(
            title="Pilih file Excel Anda", filetypes=[("File Excel", "*.xlsx *.xls"), ("Semua File", "*.*")])
        if not filepath: return
        try:
            df = pd.read_excel(filepath)
            df.dropna(how='all', inplace=True)
            required_cols = ['Nama Kegiatan', 'Durasi', 'Dependensi']
            if not all(col in df.columns for col in required_cols):
                messagebox.showerror("Error", f"File Excel harus memiliki kolom: {', '.join(required_cols)}")
                return
            df = df[required_cols].copy()
            
            # Cleaning Data
            df['Dependensi'] = df['Dependensi'].fillna('').astype(str).str.replace('.0', '', regex=False)
            df['Nama Kegiatan'] = df['Nama Kegiatan'].astype(str).str.strip()
            df['Durasi'] = pd.to_numeric(df['Durasi'], errors='coerce').astype('Int64') # Mengubah ke integer
            
            if df['Nama Kegiatan'].duplicated().any():
                dupes = df[df['Nama Kegiatan'].duplicated()]['Nama Kegiatan'].tolist()
                messagebox.showerror("Error Impor", f"Ada nama kegiatan yang duplikat: {', '.join(dupes)}.")
                return
            if df['Durasi'].isnull().any() or (df['Durasi'] <= 0).any():
                 messagebox.showerror("Error Impor", "Kolom Durasi harus berisi angka positif yang valid.")
                 return
                 
            self.activities_df = df
            self.update_activity_table()
            messagebox.showinfo("Sukses", f"{len(df)} kegiatan berhasil diimpor.")
        except Exception as e:
            messagebox.showerror("Error Impor", f"Gagal membaca file Excel: {e}")

    def run_analysis(self):
        if self.editing_mode: self.exit_edit_mode()
        if self.activities_df.empty:
            messagebox.showerror("Error", "Tidak ada kegiatan untuk dianalisis.")
            return
        try:
            self.results_df, self.critical_path_names = self.calculate_cpm()
            self.display_cpm_results()
            self.draw_network_diagram()
            self.draw_gantt_chart()
            messagebox.showinfo("Sukses", "Analisis CPM dan pembuatan diagram selesai.")
            self.notebook.select(self.cpm_tab)
        except ValueError as e:
             messagebox.showerror("Analisis Gagal (Data Input)", str(e))
        except Exception as e:
            messagebox.showerror("Analisis Gagal (Umum)", f"Terjadi kesalahan: {e}")

    def calculate_cpm(self):
        df = self.activities_df.copy()
        df.set_index('Nama Kegiatan', inplace=True)
        all_activities = set(df.index)
        predecessors = {name: [] for name in all_activities}
        successors = {name: [] for name in all_activities}
        
        # 1. Parsing Dependensi dan Cek Keberadaan Node
        for name, row in df.iterrows():
            deps_str = str(row.get('Dependensi', '')).strip()
            if deps_str:
                deps = [d.strip() for d in deps_str.split(',')]
                for dep_name in deps:
                    if dep_name not in all_activities:
                        raise ValueError(f"Dependensi '{dep_name}' untuk '{name}' tidak valid.")
                    if dep_name == name:
                         raise ValueError(f"Kegiatan '{name}' tidak boleh menjadi dependensi dirinya sendiri.")
                    predecessors[name].append(dep_name)
                    successors[dep_name].append(name)
                    
        # 2. Topological Sort (Cek Sirkular)
        in_degree = {u: len(predecessors[u]) for u in all_activities}
        queue = deque([u for u, deg in in_degree.items() if deg == 0])
        topo_order = []
        temp_in_degree = in_degree.copy()
        
        while queue:
            u = queue.popleft()
            topo_order.append(u)
            for v in successors[u]:
                temp_in_degree[v] -= 1
                if temp_in_degree[v] == 0:
                    queue.append(v)
        
        if len(topo_order) != len(all_activities):
            raise ValueError("Terdeteksi dependensi sirkular atau kegiatan yang hilang.")
            
        # 3. Forward Pass (ES & EF)
        df['ES'] = 0
        df['EF'] = 0
        for activity in topo_order:
            es = max([df.loc[p, 'EF'] for p in predecessors[activity]], default=0)
            df.loc[activity, 'ES'] = es
            df.loc[activity, 'EF'] = es + df.loc[activity, 'Durasi']
            
        # 4. Backward Pass (LF & LS)
        project_finish_time = df['EF'].max()
        df['LF'] = project_finish_time
        df['LS'] = 0
        
        for activity in reversed(topo_order):
            # Mengambil min LS dari semua successor. Jika tidak ada successor, gunakan Project Finish Time.
            lf = min([df.loc[s, 'LS'] for s in successors[activity]], default=project_finish_time)
            df.loc[activity, 'LF'] = lf
            df.loc[activity, 'LS'] = lf - df.loc[activity, 'Durasi']
            
        # 5. Slack dan Jalur Kritis
        df['Slack'] = df['LS'] - df['ES']
        critical_path_names = df[df['Slack'] == 0].index.tolist()
        
        return df.reset_index(), critical_path_names

    def display_cpm_results(self):
        for widget in self.cpm_tab.winfo_children(): widget.destroy()
        if not hasattr(self, 'results_df'): return
        
        container = ttk.Frame(self.cpm_tab, style="White.TFrame")
        container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5) 

        # --- Tabel Hasil CPM ---
        table_frame = ttk.Frame(container, style="White.TFrame")
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        
        cols = ['ID Kegiatan', 'Durasi', 'ES', 'EF', 'LS', 'LF', 'Slack']
        df_cols = ['Nama Kegiatan', 'Durasi', 'ES', 'EF', 'LS', 'LF', 'Slack']
        tree = ttk.Treeview(table_frame, columns=cols, show='headings', style="Custom.Treeview")

        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=100, anchor=tk.CENTER, stretch=True)
        tree.column('ID Kegiatan', width=150, anchor=tk.W, stretch=True)

        tree.tag_configure('critical', background=COLOR_ACCENT, foreground='white', font=("Segoe UI", 10, "bold"))
        tree.tag_configure('non_critical', background='#F3F3F3', foreground='black')

        for _, row in self.results_df.iterrows():
            values = [row[c] if c == 'Nama Kegiatan' else int(row[c]) for c in df_cols]
            tag = 'critical' if row['Nama Kegiatan'] in self.critical_path_names else 'non_critical'
            tree.insert('', tk.END, values=values, tags=(tag,))
        
        tree.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.grid(row=0, column=1, sticky="ns", pady=5)

        # --- FRAME KETERANGAN RUMUS ---
        info_frame = ttk.LabelFrame(container, text="📘 Keterangan & Rumus CPM", padding=10, style="TLabelframe")
        info_frame.pack(fill=tk.X, padx=5, pady=(5, 0))

        # Tambahkan informasi durasi proyek
        project_duration = self.results_df['EF'].max()
        
        rumus = {
            "ES (Early Start)": "Waktu paling awal sebuah kegiatan dapat dimulai.",
            "EF (Early Finish)": f"Waktu paling awal sebuah kegiatan dapat selesai. Rumus: EF = ES + Durasi. (Proyek Selesai: {project_duration} hari)",
            "LS (Late Start)": "Waktu paling lambat sebuah kegiatan dapat dimulai tanpa menunda proyek. Rumus: LS = LF - Durasi",
            "LF (Late Finish)": "Waktu paling lambat sebuah kegiatan dapat selesai tanpa menunda proyek.",
            "Slack": "Tenggang waktu (fleksibilitas) sebuah kegiatan. Rumus: Slack = LS - ES",
            "Jalur Kritis": f"Rangkaian kegiatan dengan **Slack = 0**. (Total: {len(self.critical_path_names)} kegiatan)"
        }
        
        for i, (istilah, keterangan) in enumerate(rumus.items()):
            # Menggunakan grid untuk menata keterangan agar rapi
            info_frame.columnconfigure(2, weight=1)
            ttk.Label(info_frame, text=istilah, style="Bold.TLabel").grid(row=i, column=0, sticky="w", padx=5, pady=2)
            ttk.Label(info_frame, text=":").grid(row=i, column=1, sticky="w", padx=5, pady=2)
            ttk.Label(info_frame, text=keterangan, wraplength=700, justify=tk.LEFT).grid(row=i, column=2, sticky="w", padx=5, pady=2)

    def draw_diagram_on_canvas(self, fig, master_frame):
        # Mengatur warna latar belakang figure matplotlib agar sesuai dengan tema putih
        fig.patch.set_facecolor(COLOR_FRAME_BG) 
        
        for widget in master_frame.winfo_children():
            widget.destroy()
        canvas = FigureCanvasTkAgg(fig, master=master_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_diagram_legend(self, parent_frame):
        legend_frame = ttk.LabelFrame(parent_frame, text="💡 Petunjuk Kotak Kegiatan", style="TLabelframe")
        legend_frame.pack(pady=(5, 10), padx=5, fill=tk.X)
        
        fig = plt.figure(figsize=(4.0, 1.2), facecolor=COLOR_FRAME_BG)
        ax = fig.add_subplot(111)
        label_text = (f"{'ES':^5}|{'Durasi':^6}|{'EF':^5}\n"
                      f"{'ID Kegiatan':^18}\n"
                      f"{'LS':^5}|{'Slack':^6}|{'LF':^5}")
        
        ax.text(0.5, 0.5, label_text, ha='center', va='center', fontsize=10,
                bbox=dict(boxstyle="round,pad=0.5", fc="#E1F5FE", ec=COLOR_PRIMARY, lw=1.5),
                fontfamily='monospace', fontweight='bold')
        
        ax.text(0.5, -0.2, "Kotak Jalur Kritis memiliki batas Merah", ha='center', va='top', fontsize=9, color=COLOR_ACCENT, fontweight='bold')

        ax.axis('off')
        fig.tight_layout(pad=0.1)
        canvas = FigureCanvasTkAgg(fig, master=legend_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(pady=5)

    def draw_network_diagram(self):
        for widget in self.network_tab.winfo_children():
            widget.destroy()
        if not hasattr(self, 'results_df'): return
        container = ttk.Frame(self.network_tab, style="White.TFrame")
        container.pack(fill=tk.BOTH, expand=True)
        self.create_diagram_legend(container)
        diagram_frame = ttk.Frame(container, style="White.TFrame")
        diagram_frame.pack(fill=tk.BOTH, expand=True)

        fig, ax = plt.subplots(figsize=(14, 9))
        G = nx.DiGraph()
        all_activities = set(self.activities_df['Nama Kegiatan'])
        predecessors = {name: [] for name in all_activities}
        
        # Build Graph and Predecessor list
        for _, row in self.activities_df.iterrows():
            name = row['Nama Kegiatan']
            G.add_node(name)
            deps_str = str(row.get('Dependensi', ''))
            if deps_str and deps_str.strip():
                deps = [d.strip() for d in deps_str.split(',')]
                for dep_name in deps:
                    predecessors[name].append(dep_name)
                    G.add_edge(dep_name, name)
        
        # Calculate Layers for positioning
        layers = {node: 0 for node in G.nodes()}
        try:
            for node in nx.topological_sort(G):
                if predecessors[node]:
                    layers[node] = max(layers[p] for p in predecessors[node]) + 1
        except nx.NetworkXUnfeasible:
            messagebox.showerror("Error Diagram", "Terdeteksi dependensi sirkular saat membuat diagram.")
            return

        # Position nodes based on layers
        pos = {}
        layer_counts = defaultdict(int)
        for node in G.nodes():
            layer_counts[layers[node]] += 1
        layer_y_offsets = defaultdict(int)
        sorted_nodes_by_layer = sorted(G.nodes(), key=lambda n: (layers[n], n))
        for node in sorted_nodes_by_layer:
            layer = layers[node]
            total_in_layer = layer_counts[layer]
            start_y = (total_in_layer - 1) / 2.0
            pos[node] = (layer * 2, start_y - layer_y_offsets[layer]) 
            layer_y_offsets[layer] += 1
        
        # Node Styling
        bbox_props_normal = dict(boxstyle="round,pad=0.7", fc="#E1F5FE", ec=COLOR_PRIMARY, lw=1.5)
        bbox_props_critical = dict(boxstyle="round,pad=0.7", fc="#FFEBEE", ec=COLOR_ACCENT, lw=2.5)

        for node, (x, y) in pos.items():
            row = self.results_df[self.results_df['Nama Kegiatan'] == node].iloc[0]
            label = (f"{int(row['ES']):^5}|{int(row['Durasi']):^6}|{int(row['EF']):^5}\n"
                      f"{node:^18}\n"
                      f"{int(row['LS']):^5}|{int(row['Slack']):^6}|{int(row['LF']):^5}")
            props = bbox_props_critical if node in self.critical_path_names else bbox_props_normal
            ax.text(x, y, label, ha='center', va='center',
                      fontsize=9, bbox=props, fontfamily='monospace', zorder=10)

        # Edge Styling (Panah)
        for u, v in G.edges():
            pos_u = pos[u]
            pos_v = pos[v]
            x_u_end = pos_u[0] + 0.9 
            x_v_start = pos_v[0] - 0.9
            
            # Cek apakah panah termasuk bagian jalur kritis (hanya jika kedua node kritis)
            is_critical_edge = u in self.critical_path_names and v in self.critical_path_names

            edge_color = COLOR_ACCENT if is_critical_edge else 'gray'
            lw_val = 2.0 if is_critical_edge else 1.0

            arrow = patches.FancyArrowPatch(
                (x_u_end, pos_u[1]), 
                (x_v_start, pos_v[1]),
                arrowstyle='-|>',
                color=edge_color,
                mutation_scale=20,
                connectionstyle='arc3,rad=0.0', # Panah Lurus
                zorder=1,
                linewidth=lw_val
            )
            ax.add_patch(arrow)

        # Plot Limits and Titles
        max_layer = max(layers.values()) if layers else 0
        max_nodes_in_layer = max(layer_counts.values()) if layer_counts else 1
        ax.set_xlim(-1, (max_layer + 1) * 2)
        ax.set_ylim(-(max_nodes_in_layer / 2) - 1, (max_nodes_in_layer / 2) + 1)
        ax.set_title("Network Diagram Proyek (Aktivitas pada Node)", fontsize=16, fontweight='bold', color=COLOR_PRIMARY)
        ax.axis('off')
        plt.tight_layout()
        self.network_fig = fig
        self.draw_diagram_on_canvas(fig, diagram_frame)

    def draw_gantt_chart(self):
        for widget in self.gantt_tab.winfo_children(): widget.destroy()
        if not hasattr(self, 'results_df'): return
        fig, ax = plt.subplots(figsize=(12, 8))
        fig.patch.set_facecolor(COLOR_FRAME_BG) 

        # Urutkan berdasarkan ES untuk tampilan yang lebih logis
        df = self.results_df.sort_values(by='ES', ascending=False).reset_index(drop=True)
        colors = [COLOR_ACCENT if row['Nama Kegiatan'] in self.critical_path_names else COLOR_PRIMARY for _, row in df.iterrows()]
        
        ax.barh(df['Nama Kegiatan'], df['Durasi'], left=df['ES'], height=0.7, color=colors, edgecolor='none', zorder=3, alpha=0.9)
        
        ax.set_xlabel("Durasi Proyek (Hari)", fontweight='bold', fontsize=11)
        ax.set_ylabel("Nama Kegiatan", fontweight='bold', fontsize=11)
        ax.set_title("Gantt Chart Proyek (Jalur Kritis: Merah)", fontsize=15, fontweight='bold', color=COLOR_PRIMARY)
        
        ax.grid(True, which='major', axis='x', linestyle=':', linewidth=0.7, color='gray', zorder=0)
        ax.invert_yaxis()
        
        for index, row in df.iterrows():
            ax.text(row['ES'] + row['Durasi']/2, index, str(int(row['Durasi'])), 
                    va='center', ha='center', color='white', fontweight='bold', fontsize=9)
        
        ax.tick_params(axis='x', labelsize=10)
        ax.tick_params(axis='y', labelsize=10)
        
        plt.tight_layout()
        self.gantt_fig = fig
        self.draw_diagram_on_canvas(fig, self.gantt_tab)

    def export_results(self):
        if not hasattr(self, 'results_df'):
            messagebox.showerror("Error", "Belum ada hasil untuk diekspor.")
            return
        if not (hasattr(self, 'network_fig') and hasattr(self, 'gantt_fig')):
            messagebox.showerror("Error", "Diagram belum dibuat. Silakan klik 'HITUNG & BUAT DIAGRAM' terlebih dahulu.")
            return
            
        filepath = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("File Excel", "*.xlsx")], title="Simpan Hasil Analisis")
        if not filepath: return
        try:
            # Simpan diagram ke buffer
            network_image_stream = io.BytesIO()
            self.network_fig.savefig(network_image_stream, format='png', dpi=300, bbox_inches='tight', facecolor=COLOR_FRAME_BG)
            network_image_stream.seek(0)
            gantt_image_stream = io.BytesIO()
            self.gantt_fig.savefig(gantt_image_stream, format='png', dpi=300, bbox_inches='tight', facecolor=COLOR_FRAME_BG)
            gantt_image_stream.seek(0)
            
            # Tulis ke Excel
            with pd.ExcelWriter(filepath, engine='xlsxwriter') as writer:
                # 1. Sheet Hasil CPM
                export_df = self.results_df.copy()
                cols_to_int = ['Durasi', 'ES', 'EF', 'LS', 'LF', 'Slack']
                for col in cols_to_int:
                    export_df[col] = export_df[col].astype(int)
                export_df.to_excel(writer, sheet_name='Hasil CPM', index=False)
                
                # 2. Sheet Network Diagram
                workbook = writer.book
                worksheet_network = workbook.add_worksheet('Network Diagram')
                worksheet_network.insert_image('B2', 'network_diagram.png', {'image_data': network_image_stream, 'x_scale': 0.7, 'y_scale': 0.7})
                
                # 3. Sheet Gantt Chart
                worksheet_gantt = workbook.add_worksheet('Gantt Chart')
                worksheet_gantt.insert_image('B2', 'gantt_chart.png', {'image_data': gantt_image_stream, 'x_scale': 0.7, 'y_scale': 0.7})
                
            messagebox.showinfo("Sukses", f"Hasil berhasil diekspor ke {filepath}")
        except Exception as e:
            messagebox.showerror("Error Ekspor", f"Gagal mengekspor file: {e}")

if __name__ == "__main__":
    root = ThemedTk(theme="arc")
    app = ProjectSchedulerApp(root)
    root.mainloop()