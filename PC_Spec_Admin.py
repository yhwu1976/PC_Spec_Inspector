# -*- coding: utf-8 -*-
"""
PC_Spec_Admin.py
功能：以視覺化介面查詢 / 檢視 / 修改 已匯入 MSSQL 的電腦規格資料。
新增：可瀏覽每台電腦的「軟體清單」（Software_Inventory），並提供「包含系統元件」勾選切換

相依：pyodbc、tkinter
設定：沿用 PC_Spec_Inspector.py 的 config.ini 檔（[mssql] 節點）
      - server, database, table(=PC_Specs), driver, uid, pwd, encrypt, trust_server_certificate, timeout_seconds
資料表：
  1) PC_Specs（主要清單，ComputerName 唯一）
  2) NIC_Info（查看每台電腦的多張網卡）
  3) User_Info（查看使用者歷史）
  4) Software_Inventory（每台電腦安裝軟體清單；Inspector 端會寫入）
"""
import os, sys, json, datetime, configparser, tkinter as tk
from tkinter import ttk, messagebox
try:
    import pyodbc
except ImportError:
    import tkinter as _tk
    _r = _tk.Tk(); _r.withdraw()
    messagebox.showerror("缺少套件", "請先安裝：\n\npip install pyodbc")
    sys.exit(1)

APP_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
CONFIG_FILE = os.path.join(APP_DIR, "config.ini")

# -------------------- 設定讀取 --------------------
def load_mssql_config():
    cfg = configparser.ConfigParser()
    if not os.path.exists(CONFIG_FILE):
        messagebox.showerror("缺少設定檔", f"找不到 config.ini\n請先在此資料夾建立：{CONFIG_FILE}")
        raise SystemExit
    cfg.read(CONFIG_FILE, encoding="utf-8")
    m = cfg["mssql"]
    return {
        "server":  m.get("server"),
        "database":m.get("database"),
        "table":   m.get("table", "PC_Specs"),
        "driver":  m.get("driver", "{ODBC Driver 17 for SQL Server}"),
        "uid":     m.get("uid"),
        "pwd":     m.get("pwd"),
        "encrypt": m.get("encrypt", "no"),
        "trust":   m.get("trust_server_certificate", "yes"),
        "timeout": m.getint("timeout_seconds", 8),
    }

def mssql_connect():
    ms = load_mssql_config()
    conn_str=(f"DRIVER={ms['driver']};SERVER={ms['server']};DATABASE={ms['database']};"
              f"UID={ms['uid']};PWD={ms['pwd']};Encrypt={ms['encrypt']};"
              f"TrustServerCertificate={ms['trust']};Connection Timeout={ms['timeout']};")
    return pyodbc.connect(conn_str)

def ensure_tables():
    """確保四個資料表存在。此結構與 Inspector 相容。"""
    ms = load_mssql_config()
    with mssql_connect() as conn:
        cur = conn.cursor()
        # PC_Specs
        cur.execute(f"""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[{ms['table']}]') AND type='U')
BEGIN CREATE TABLE [dbo].[{ms['table']}](
 Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,
 ComputerName NVARCHAR(128) UNIQUE,
 CPU NVARCHAR(512),
 RAM NVARCHAR(64),
 Disk NVARCHAR(128),
 PrimaryIP NVARCHAR(64),
 NICsJson NVARCHAR(MAX),
 Department NVARCHAR(64),
 UserName NVARCHAR(128),
 Ext NVARCHAR(32)
); END;""")
        # NIC_Info
        cur.execute("""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[NIC_Info]') AND type='U')
BEGIN CREATE TABLE [dbo].[NIC_Info](
 Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,
 ComputerName NVARCHAR(128),
 NIC_Name NVARCHAR(256),
 MAC NVARCHAR(64),
 IPv4 NVARCHAR(64)
); END;""")
        # User_Info
        cur.execute("""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[User_Info]') AND type='U')
BEGIN CREATE TABLE [dbo].[User_Info](
 Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,
 ComputerName NVARCHAR(128),
 Department NVARCHAR(64),
 UserName NVARCHAR(128),
 Ext NVARCHAR(32)
); END;""")
        # Software_Inventory
        cur.execute("""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[Software_Inventory]') AND type='U')
BEGIN CREATE TABLE [dbo].[Software_Inventory](
 Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,
 ComputerName NVARCHAR(128),
 SoftName NVARCHAR(512),
 Version NVARCHAR(128),
 Publisher NVARCHAR(256),
 InstallDate NVARCHAR(32),
 IsSystemComponent BIT,
 UninstallKey NVARCHAR(512)
);
CREATE INDEX IX_Software_Inventory_ComputerName ON [dbo].[Software_Inventory](ComputerName);
END;""")
        conn.commit()

# -------------------- 資料存取 --------------------
def query_pc_specs(keyword=""):
    """依關鍵字搜尋：掃描 ComputerName/Department/UserName/PrimaryIP/CPU/RAM/Disk"""
    ms = load_mssql_config()
    sql = f"""SELECT Id, DetectDate, ComputerName, Department, UserName, Ext,
                     CPU, RAM, Disk, PrimaryIP, NICsJson
              FROM [dbo].[{ms['table']}]
              WHERE (? = '' OR
                     ComputerName LIKE '%' + ? + '%' OR
                     Department  LIKE '%' + ? + '%' OR
                     UserName    LIKE '%' + ? + '%' OR
                     PrimaryIP   LIKE '%' + ? + '%' OR
                     CPU         LIKE '%' + ? + '%' OR
                     RAM         LIKE '%' + ? + '%' OR
                     Disk        LIKE '%' + ? + '%')
              ORDER BY DetectDate DESC;"""
    kw = keyword.strip()
    params = [kw] * 8
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(sql, params)
        rows = cur.fetchall()
    return rows

def get_nics_by_computer(computer_name):
    sql = """SELECT DetectDate, NIC_Name, MAC, IPv4
             FROM [dbo].[NIC_Info]
             WHERE ComputerName = ?
             ORDER BY DetectDate DESC, NIC_Name"""
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(sql, computer_name)
        return cur.fetchall()

def get_user_history(computer_name):
    sql = """SELECT DetectDate, Department, UserName, Ext
             FROM [dbo].[User_Info]
             WHERE ComputerName=?
             ORDER BY DetectDate DESC"""
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(sql, computer_name)
        return cur.fetchall()

def get_software_by_computer(computer_name, include_system=False):
    """
    讀取指定電腦的軟體清單。
    include_system=False 時，會過濾掉系統元件（IsSystemComponent=1）。
    """
    if include_system:
        sql = """SELECT DetectDate, SoftName, Version, Publisher, InstallDate, IsSystemComponent
                 FROM [dbo].[Software_Inventory]
                 WHERE ComputerName=?
                 ORDER BY SoftName"""
        params = (computer_name,)
    else:
        sql = """SELECT DetectDate, SoftName, Version, Publisher, InstallDate, IsSystemComponent
                 FROM [dbo].[Software_Inventory]
                 WHERE ComputerName=?
                   AND (IsSystemComponent IS NULL OR IsSystemComponent = 0)
                 ORDER BY SoftName"""
        params = (computer_name,)
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(sql, params)
        return cur.fetchall()

def update_pc_specs(row_id, fields: dict):
    """僅更新允許修改的欄位"""
    allowed = ("Department","UserName","Ext","PrimaryIP","CPU","RAM","Disk")
    sets = []
    params = []
    for k,v in fields.items():
        if k in allowed:
            sets.append(f"{k} = ?")
            params.append(v)
    if not sets:
        return 0
    params.append(row_id)
    ms = load_mssql_config()
    sql = f"UPDATE [dbo].[{ms['table']}] SET {', '.join(sets)} WHERE Id = ?"
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(sql, *params)
        conn.commit()
        return cur.rowcount

def delete_pc_spec(row_id):
    ms = load_mssql_config()
    with mssql_connect() as conn:
        cur = conn.cursor()
        cur.execute(f"SELECT ComputerName FROM [dbo].[{ms['table']}] WHERE Id=?", row_id)
        r = cur.fetchone()
        if not r: return 0
        cname = r[0]
        cur.execute("DELETE FROM [dbo].[NIC_Info] WHERE ComputerName=?", cname)
        cur.execute("DELETE FROM [dbo].[Software_Inventory] WHERE ComputerName=?", cname)
        cur.execute(f"DELETE FROM [dbo].[{ms['table']}] WHERE Id=?", row_id)
        conn.commit()
        return 1

# -------------------- 介面 --------------------
class AdminApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PC 規格資料庫 - 查詢/編輯")
        self.geometry("1200x720")
        # 狀態列
        self.status = tk.StringVar(value="就緒")
        # 上方查詢區
        self._build_search_bar()
        # 中間清單
        self._build_list()
        # 右側明細
        self._build_detail()
        # 底部狀態 & 按鈕
        self._build_footer()

        # 初始載入
        try:
            ensure_tables()
            self.refresh_list()
        except Exception as e:
            messagebox.showerror("初始化失敗", str(e))

    # --- 區塊 ---
    def _build_search_bar(self):
        frm = ttk.LabelFrame(self, text="查詢")
        frm.pack(fill="x", padx=10, pady=10)
        ttk.Label(frm, text="關鍵字：").pack(side="left", padx=(10,4), pady=6)
        self.ent_kw = ttk.Entry(frm, width=40)
        self.ent_kw.pack(side="left", padx=4, pady=6)
        ttk.Button(frm, text="搜尋", command=self.refresh_list).pack(side="left", padx=6)
        ttk.Button(frm, text="清除", command=self._clear_kw).pack(side="left", padx=6)

    def _build_list(self):
        container = ttk.Frame(self)
        container.pack(fill="both", expand=True, padx=10, pady=(0,10))

        self.tree = ttk.Treeview(container, columns=(
            "Id","DetectDate","ComputerName","Department","UserName","Ext",
            "CPU","RAM","Disk","PrimaryIP"
        ), show="headings", selectmode="browse")
        # 欄位標題
        self.tree.heading("Id", text="ID")
        self.tree.heading("DetectDate", text="偵測日期")
        self.tree.heading("ComputerName", text="電腦名稱")
        self.tree.heading("Department", text="部門")
        self.tree.heading("UserName", text="使用者")
        self.tree.heading("Ext", text="分機")
        self.tree.heading("CPU", text="CPU")
        self.tree.heading("RAM", text="記憶體")
        self.tree.heading("Disk", text="硬碟")
        self.tree.heading("PrimaryIP", text="IP")

        # 欄寬
        self.tree.column("Id", width=60, anchor="center")
        self.tree.column("DetectDate", width=150, anchor="center")
        self.tree.column("ComputerName", width=180)
        self.tree.column("Department", width=120, anchor="center")
        self.tree.column("UserName", width=140, anchor="center")
        self.tree.column("Ext", width=80, anchor="center")
        self.tree.column("CPU", width=260)
        self.tree.column("RAM", width=90, anchor="center")
        self.tree.column("Disk", width=140, anchor="center")
        self.tree.column("PrimaryIP", width=130, anchor="center")

        vsb = ttk.Scrollbar(container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        self.tree.bind("<<TreeviewSelect>>", self._on_row_selected)
        self.tree.bind("<Double-1>", self._open_nics)

    def _build_detail(self):
        frm = ttk.LabelFrame(self, text="明細（可修改後按「儲存變更」）")
        frm.pack(fill="x", padx=10, pady=(0,10))

        # 左半
        left = ttk.Frame(frm)
        left.pack(side="left", fill="x", expand=True, padx=10, pady=10)
        self.var_id = tk.StringVar()
        self.var_detect = tk.StringVar()
        self.var_cname = tk.StringVar()
        self.var_dept = tk.StringVar()
        self.var_user = tk.StringVar()
        self.var_ext = tk.StringVar()
        ttk.Label(left, text="ID：").grid(row=0, column=0, sticky="e"); ttk.Label(left, textvariable=self.var_id).grid(row=0, column=1, sticky="w")
        ttk.Label(left, text="偵測日期：").grid(row=1, column=0, sticky="e"); ttk.Label(left, textvariable=self.var_detect).grid(row=1, column=1, sticky="w")
        ttk.Label(left, text="電腦名稱：").grid(row=2, column=0, sticky="e"); ttk.Label(left, textvariable=self.var_cname).grid(row=2, column=1, sticky="w")

        ttk.Label(left, text="部門：").grid(row=3, column=0, sticky="e"); self.ent_dept = ttk.Entry(left, textvariable=self.var_dept, width=24); self.ent_dept.grid(row=3, column=1, sticky="w")
        ttk.Label(left, text="使用者：").grid(row=4, column=0, sticky="e"); self.ent_user = ttk.Entry(left, textvariable=self.var_user, width=24); self.ent_user.grid(row=4, column=1, sticky="w")
        ttk.Label(left, text="分機：").grid(row=5, column=0, sticky="e"); self.ent_ext  = ttk.Entry(left, textvariable=self.var_ext, width=24);  self.ent_ext.grid(row=5, column=1, sticky="w")

        # 右半
        right = ttk.Frame(frm)
        right.pack(side="left", fill="x", expand=True, padx=10, pady=10)
        self.var_cpu = tk.StringVar()
        self.var_ram = tk.StringVar()
        self.var_disk = tk.StringVar()
        self.var_ip = tk.StringVar()
        ttk.Label(right, text="CPU：").grid(row=0, column=0, sticky="e"); self.ent_cpu  = ttk.Entry(right, textvariable=self.var_cpu, width=70); self.ent_cpu.grid(row=0, column=1, sticky="w")
        ttk.Label(right, text="記憶體：").grid(row=1, column=0, sticky="e"); self.ent_ram  = ttk.Entry(right, textvariable=self.var_ram, width=30); self.ent_ram.grid(row=1, column=1, sticky="w")
        ttk.Label(right, text="硬碟：").grid(row=2, column=0, sticky="e"); self.ent_disk = ttk.Entry(right, textvariable=self.var_disk, width=40); self.ent_disk.grid(row=2, column=1, sticky="w")
        ttk.Label(right, text="主要 IP：").grid(row=3, column=0, sticky="e"); self.ent_ip   = ttk.Entry(right, textvariable=self.var_ip, width=30);  self.ent_ip.grid(row=3, column=1, sticky="w")

    def _build_footer(self):
        frm = ttk.Frame(self)
        frm.pack(fill="x", padx=10, pady=(0,10))
        ttk.Button(frm, text="儲存變更", command=self.save_changes).pack(side="left", padx=6)
        ttk.Button(frm, text="查看網卡...", command=self._open_nics).pack(side="left", padx=6)
        ttk.Button(frm, text="使用者歷史...", command=self._open_user_hist).pack(side="left", padx=6)
        ttk.Button(frm, text="軟體清單...", command=self._open_software).pack(side="left", padx=6)
        ttk.Button(frm, text="刪除這筆", command=self._delete_row).pack(side="left", padx=6)
        ttk.Label(frm, textvariable=self.status, anchor="w").pack(side="right")

    # --- 事件 ---
    def _clear_kw(self):
        self.ent_kw.delete(0, "end")
        self.refresh_list()

    def refresh_list(self):
        kw = self.ent_kw.get().strip()
        try:
            rows = query_pc_specs(kw)
            # 清空
            for i in self.tree.get_children():
                self.tree.delete(i)
            # 填入
            for r in rows:
                rid = r[0]
                dt  = r[1].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[1], datetime.datetime) else str(r[1])
                self.tree.insert("", "end", iid=str(rid), values=(
                    r[0], dt, r[2], r[3] or "", r[4] or "", r[5] or "",
                    r[6] or "", r[7] or "", r[8] or "", r[9] or ""
                ))
            self.status.set(f"載入 {len(rows)} 筆")
        except Exception as e:
            messagebox.showerror("查詢失敗", str(e))

    def _on_row_selected(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        vals = self.tree.item(iid, "values")
        # 依欄位順序寫入明細
        self.var_id.set(vals[0])
        self.var_detect.set(vals[1])
        self.var_cname.set(vals[2])
        self.var_dept.set(vals[3])
        self.var_user.set(vals[4])
        self.var_ext.set(vals[5])
        self.var_cpu.set(vals[6])
        self.var_ram.set(vals[7])
        self.var_disk.set(vals[8])
        self.var_ip.set(vals[9])

    def save_changes(self):
        if not self.var_id.get():
            messagebox.showinfo("提示", "請先在上方清單選擇一筆資料")
            return
        fields = {
            "Department": self.var_dept.get().strip(),
            "UserName":   self.var_user.get().strip(),
            "Ext":        self.var_ext.get().strip(),
            "CPU":        self.var_cpu.get().strip(),
            "RAM":        self.var_ram.get().strip(),
            "Disk":       self.var_disk.get().strip(),
            "PrimaryIP":  self.var_ip.get().strip(),
        }
        try:
            n = update_pc_specs(int(self.var_id.get()), fields)
            if n:
                messagebox.showinfo("成功", "已儲存變更")
                self.refresh_list()
            else:
                messagebox.showinfo("沒有變更", "未偵測到可修改欄位或資料相同")
        except Exception as e:
            messagebox.showerror("儲存失敗", str(e))

    def _open_nics(self, _evt=None):
        cname = self.var_cname.get().strip()
        if not cname:
            messagebox.showinfo("提示", "請先選擇一筆資料")
            return
        try:
            rows = get_nics_by_computer(cname)
        except Exception as e:
            messagebox.showerror("讀取失敗", str(e))
            return
        win = tk.Toplevel(self)
        win.title(f"{cname} - 網卡清單")
        tree = ttk.Treeview(win, columns=("dt","name","mac","ip"), show="headings", height=14)
        for col, text, w in (("dt","日期",160),("name","名稱",280),("mac","MAC",160),("ip","IPv4",160)):
            tree.heading(col, text=text); tree.column(col, width=w, anchor="w")
        for r in rows:
            dt = r[0].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[0], datetime.datetime) else str(r[0])
            tree.insert("", "end", values=(dt, r[1] or "", r[2] or "", r[3] or ""))
        vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True, padx=(10,0), pady=10)
        vsb.pack(side="right", fill="y", padx=(0,10), pady=10)

    def _open_user_hist(self):
        cname = self.var_cname.get().strip()
        if not cname:
            messagebox.showinfo("提示", "請先選擇一筆資料")
            return
        try:
            rows = get_user_history(cname)
        except Exception as e:
            messagebox.showerror("讀取失敗", str(e))
            return
        win = tk.Toplevel(self)
        win.title(f"{cname} - 使用者歷史")
        tree = ttk.Treeview(win, columns=("dt","dept","user","ext"), show="headings", height=14)
        for col, text, w in (("dt","日期",160),("dept","部門",140),("user","使用者",180),("ext","分機",120)):
            tree.heading(col, text=text); tree.column(col, width=w, anchor="w")
        for r in rows:
            dt = r[0].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[0], datetime.datetime) else str(r[0])
            tree.insert("", "end", values=(dt, r[1] or "", r[2] or "", r[3] or ""))
        vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True, padx=(10,0), pady=10)
        vsb.pack(side="right", fill="y", padx=(0,10), pady=10)

    def _open_software(self):
        cname = self.var_cname.get().strip()
        if not cname:
            messagebox.showinfo("提示", "請先選擇一筆資料")
            return

        # 視窗
        win = tk.Toplevel(self)
        win.title(f"{cname} - 安裝軟體清單")

        # 上方工具列：包含系統元件 (即時切換)
        toolbar = ttk.Frame(win)
        toolbar.pack(fill="x", padx=10, pady=(10, 0))
        include_var = tk.BooleanVar(value=False)  # 預設不包含系統元件
        ttk.Checkbutton(toolbar, text="包含系統元件", variable=include_var, command=lambda: load_rows()).pack(side="left")

        # 清單
        tree = ttk.Treeview(win, columns=("dt","name","ver","pub","date","sys"), show="headings", height=18)
        cfgs = (
            ("dt","日期",150),
            ("name","軟體名稱",340),
            ("ver","版本",140),
            ("pub","發行者",220),
            ("date","安裝日期",110),
            ("sys","系統元件",100),
        )
        for col, text, w in cfgs:
            tree.heading(col, text=text); tree.column(col, width=w, anchor="w")
        vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True, padx=(10,0), pady=10)
        vsb.pack(side="right", fill="y", padx=(0,10), pady=10)

        # 下方狀態
        status_var = tk.StringVar(value="")
        ttk.Label(win, textvariable=status_var, anchor="w").pack(fill="x", padx=10, pady=(0,10))

        def load_rows():
            try:
                rows = get_software_by_computer(cname, include_system=include_var.get())
            except Exception as e:
                messagebox.showerror("讀取失敗", str(e))
                return
            # 清空並填入
            for i in tree.get_children():
                tree.delete(i)
            cnt = 0
            for r in rows:
                dt = r[0].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[0], datetime.datetime) else str(r[0])
                sysflag = "是" if (r[5] in (1, True)) else "否"
                tree.insert("", "end", values=(dt, r[1] or "", r[2] or "", r[3] or "", r[4] or "", sysflag))
                cnt += 1
            if include_var.get():
                status_var.set(f"共 {cnt} 筆（含系統元件）")
            else:
                status_var.set(f"共 {cnt} 筆（已排除系統元件）")

        # 初次載入
        load_rows()

    def _delete_row(self):
        if not self.var_id.get():
            messagebox.showinfo("提示", "請先選擇一筆資料")
            return
        if not messagebox.askyesno("確認", "確定要刪除這筆資料？\n（會同時刪除其 NIC_Info 與 Software_Inventory 記錄）"):
            return
        try:
            n = delete_pc_spec(int(self.var_id.get()))
            if n:
                messagebox.showinfo("完成", "已刪除")
                self.refresh_list()
                # 清空明細
                self.var_id.set(""); self.var_detect.set(""); self.var_cname.set("")
                self.var_dept.set(""); self.var_user.set(""); self.var_ext.set("")
                self.var_cpu.set(""); self.var_ram.set(""); self.var_disk.set(""); self.var_ip.set("")
            else:
                messagebox.showinfo("提示", "找不到這筆資料")
        except Exception as e:
            messagebox.showerror("刪除失敗", str(e))

def main():
    app = AdminApp()
    app.mainloop()

if __name__ == "__main__":
    main()
