# -*- coding: utf-8 -*-
# PC_Spec_Inspector.py
# 功能：
# - 偵測本機規格（CPU/RAM/Disk/NIC）
# - UI 舒適化 + 新增三欄（部門/使用者/分機；部門清單來自 config.ini）
# - MSSQL 上傳：
#   1) PC_Specs → UPSERT (ComputerName 唯一鍵)
#   2) User_Info → INSERT (每次一筆使用資訊歷史)
#   3) NIC_Info  → DELETE 該電腦舊紀錄 + INSERT 多筆 NIC（完整網卡清單）
#   4) Software_Inventory → DELETE 該電腦舊紀錄 + INSERT 安裝軟體清單（新增/移除程式）
# - 查詢 User_Info 歷史紀錄（依當前 ComputerName）

import os, sys, csv, socket, platform, datetime, json, configparser, tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import psutil, pyodbc
except ImportError:
    root = tk.Tk(); root.withdraw()
    messagebox.showerror("缺少套件", "請先安裝：\n\npip install psutil pyodbc")
    sys.exit(1)

APP_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
CONFIG_FILE = os.path.join(APP_DIR, "config.ini")

# ===================== 設定檔 =====================
def ensure_default_config():
    if os.path.exists(CONFIG_FILE): return
    cfg = configparser.ConfigParser()
    cfg["output"] = {"dir": os.path.join(os.path.expanduser("~"), "PC_Spec_Output")}
    cfg["mssql"] = {
        "server": "172.20.110.10,1433",
        "database": "ITAssets",
        "table": "PC_Specs",
        "driver": "{ODBC Driver 17 for SQL Server}",
        "uid": "sa",
        "pwd": "Dam30Da5",
        "encrypt": "no",
        "trust_server_certificate": "yes",
        "timeout_seconds": "8"
    }
    cfg["ui"] = {"departments": "IT;HR;Finance;Sales;Operations;R&D;Administration"}
    with open(CONFIG_FILE, "w", encoding="utf-8") as f: cfg.write(f)

def load_mssql_config():
    ensure_default_config()
    cfg = configparser.ConfigParser()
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

def load_ui_departments():
    ensure_default_config()
    cfg = configparser.ConfigParser()
    cfg.read(CONFIG_FILE, encoding="utf-8")
    raw = cfg.get("ui", "departments", fallback="")
    items = [x.strip() for x in raw.split(";") if x.strip()]
    return items or ["IT"]

# ===================== 規格蒐集 =====================
CPU_BRAND = platform.processor()
if os.name == "nt":
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                             r"HARDWARE\DESCRIPTION\System\CentralProcessor\0") as key:
            CPU_BRAND, _ = winreg.QueryValueEx(key, "ProcessorNameString")
    except Exception:
        pass

def bytes_to_gb(n): return f"{(n or 0)/(1024**3):.1f} GB"
def bytes_to_tb(n): return f"{(n or 0)/(1024**4):.2f} TB"

def get_fixed_drives_total_size():
    total = 0
    for part in psutil.disk_partitions(all=False):
        try:
            total += psutil.disk_usage(part.mountpoint).total
        except Exception:
            pass
    return total

def get_nic_info():
    nics = []
    addrs = psutil.net_if_addrs()
    for if_name, addr_list in addrs.items():
        mac = ""
        ipv4s = []
        for a in addr_list:
            if getattr(psutil, "AF_LINK", object()) == a.family:
                mac = a.address
            if a.family == socket.AF_INET and not a.address.startswith("127."):
                ipv4s.append(a.address)
        if mac or ipv4s:
            nics.append({
                "name": if_name,
                "mac": mac or "-",
                "ipv4": ", ".join(ipv4s) if ipv4s else "-"
            })
    return nics

# ===================== 安裝軟體清單（新增/移除程式） =====================
def _read_reg_software_from_hive(root, subkey_path):
    """從指定登錄檔節點蒐集 Uninstall 清單"""
    items = []
    try:
        import winreg
    except Exception:
        return items  # 非 Windows 或無法載入 winreg

    try:
        with winreg.OpenKey(root, subkey_path) as h:
            for i in range(0, 100000):
                try:
                    sk_name = winreg.EnumKey(h, i)
                except OSError:
                    break
                try:
                    with winreg.OpenKey(h, sk_name) as sk:
                        def q(name, default=""):
                            try:
                                v, _ = winreg.QueryValueEx(sk, name)
                                return str(v)
                            except OSError:
                                return default
                        display_name = q("DisplayName").strip()
                        if not display_name:
                            continue  # 沒有顯示名稱就略過
                        display_version = q("DisplayVersion").strip()
                        publisher = q("Publisher").strip()
                        install_date = q("InstallDate").strip()
                        # 系統元件/更新類型（通常不需要列）
                        is_system = q("SystemComponent", "0")
                        try:
                            is_system = bool(int(is_system))
                        except Exception:
                            is_system = (is_system.lower() in ("true", "yes"))
                        release_type = q("ReleaseType").lower()

                        # 過濾常見的更新型項目；若要保留更新，將下行註解即可
                        if release_type in ("security update", "update rollup", "hotfix"):
                            continue

                        items.append({
                            "SoftName": display_name,
                            "Version": display_version or "",
                            "Publisher": publisher or "",
                            "InstallDate": install_date or "",
                            "IsSystemComponent": 1 if is_system else 0,
                            "UninstallKey": f"{subkey_path}\\{sk_name}",
                        })
                except OSError:
                    continue
    except OSError:
        pass
    return items

def get_installed_software():
    """彙整 HKLM/HKCU + 32/64 位元節點的 Uninstall 清單"""
    items = []
    try:
        import winreg
    except Exception:
        return items

    UNINSTALL = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
    WOW64 = r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"

    roots = [
        (winreg.HKEY_LOCAL_MACHINE, UNINSTALL),
        (winreg.HKEY_LOCAL_MACHINE, WOW64),
        (winreg.HKEY_CURRENT_USER,  UNINSTALL),
        (winreg.HKEY_CURRENT_USER,  WOW64),
    ]
    seen = set()
    for root, path in roots:
        for it in _read_reg_software_from_hive(root, path):
            key = (it["SoftName"], it["Version"], it["Publisher"])
            if key in seen:
                continue
            seen.add(key)
            items.append(it)
    return items

def collect_specs():
    cname = os.environ.get("COMPUTERNAME") or socket.gethostname()
    logical, physical = psutil.cpu_count(True), psutil.cpu_count(False)
    try:
        freq = psutil.cpu_freq()
        freq_str = f"{freq.current/1000:.2f} GHz" if (freq and freq.current) else "-"
    except Exception:
        freq_str = "-"
    cpu_desc = f"{CPU_BRAND} / {physical}C{logical}T / {freq_str}"
    ram_str = bytes_to_gb(psutil.virtual_memory().total)
    disk_total = get_fixed_drives_total_size()
    disk_str = f"{bytes_to_gb(disk_total)} ({bytes_to_tb(disk_total)})"
    nics = get_nic_info()
    primary_ip = next((n["ipv4"].split(",")[0] for n in nics if n["ipv4"] != "-"), "-")
    detect_date = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return {
        "computer_name": cname, "cpu": cpu_desc, "ram": ram_str,
        "disk": disk_str, "primary_ip": primary_ip, "nics": nics,
        "detect_date": detect_date
    }

# ===================== UI =====================
class SpecApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("電腦規格偵測小工具")
        self.geometry("1024x720")

        self._build_user_block()
        self._build_top_info()
        self._build_nic_table()
        self._build_buttons()
        self.status = ttk.Label(self, text="", anchor="w")
        self.status.pack(fill="x", pady=8)

        self.refresh()

    def _build_user_block(self):
        frm = ttk.LabelFrame(self, text="使用資訊")
        frm.pack(fill="x", padx=10, pady=(10, 8))
        ttk.Label(frm, text="使用部門：").grid(row=0, column=0, padx=6, pady=6, sticky="e")
        self.cmb_dept = ttk.Combobox(frm, state="readonly", values=load_ui_departments(), width=22)
        self.cmb_dept.grid(row=0, column=1, padx=6, pady=6, sticky="w")
        if self.cmb_dept["values"]: self.cmb_dept.current(0)
        ttk.Label(frm, text="使用者：").grid(row=0, column=2, padx=6, pady=6, sticky="e")
        self.ent_user = ttk.Entry(frm, width=24); self.ent_user.grid(row=0, column=3, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="聯絡分機：").grid(row=0, column=4, padx=6, pady=6, sticky="e")
        self.ent_ext = ttk.Entry(frm, width=16); self.ent_ext.grid(row=0, column=5, padx=6, pady=6, sticky="w")

    def _build_top_info(self):
        frm = ttk.LabelFrame(self, text="系統資訊")
        frm.pack(fill="x", padx=10, pady=(0, 8))
        self.lbl_date_v = ttk.Label(frm, text=""); self.lbl_date_v.grid(row=0, column=1, sticky="w")
        self.lbl_name_v = ttk.Label(frm, text=""); self.lbl_name_v.grid(row=1, column=1, sticky="w")
        self.lbl_cpu_v  = ttk.Label(frm, text="", wraplength=850); self.lbl_cpu_v.grid(row=2, column=1, sticky="w")
        self.lbl_ram_v  = ttk.Label(frm, text=""); self.lbl_ram_v.grid(row=3, column=1, sticky="w")
        self.lbl_disk_v = ttk.Label(frm, text=""); self.lbl_disk_v.grid(row=4, column=1, sticky="w")
        self.lbl_ip_v   = ttk.Label(frm, text=""); self.lbl_ip_v.grid(row=5, column=1, sticky="w")
        ttk.Label(frm, text="偵測日期：").grid(row=0, column=0, sticky="e")
        ttk.Label(frm, text="電腦名稱：").grid(row=1, column=0, sticky="e")
        ttk.Label(frm, text="CPU 規格：").grid(row=2, column=0, sticky="e")
        ttk.Label(frm, text="記憶體大小：").grid(row=3, column=0, sticky="e")
        ttk.Label(frm, text="硬碟大小：").grid(row=4, column=0, sticky="e")
        ttk.Label(frm, text="主要 IP：").grid(row=5, column=0, sticky="e")

    def _build_nic_table(self):
        frm = ttk.LabelFrame(self, text="網卡資訊（名稱 / MAC / IPv4）")
        frm.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        self.tree = ttk.Treeview(frm, columns=("name", "mac", "ipv4"), show="headings")
        self.tree.heading("name", text="介面名稱")
        self.tree.heading("mac",  text="MAC 位址")
        self.tree.heading("ipv4", text="IPv4 位址")
        self.tree.column("name", width=420, anchor="w")
        self.tree.column("mac",  width=220, anchor="center")
        self.tree.column("ipv4", width=320, anchor="w")
        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        vsb.pack(side="right", fill="y", padx=(0, 10), pady=10)

    def _build_buttons(self):
        frm = ttk.Frame(self)
        frm.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(frm, text="重新偵測", command=self.refresh).pack(side="left", padx=6)
        ttk.Button(frm, text="匯出 CSV", command=self.export_csv_dialog).pack(side="left", padx=6)
        ttk.Button(frm, text="上傳到 MSSQL", command=self.upload_to_mssql).pack(side="left", padx=6)
        ttk.Button(frm, text="查詢使用紀錄", command=self.query_user_info).pack(side="left", padx=6)

    # ===== 動作 =====
    def refresh(self):
        specs = collect_specs()
        self.lbl_date_v.config(text=specs["detect_date"])
        self.lbl_name_v.config(text=specs["computer_name"])
        self.lbl_cpu_v.config(text=specs["cpu"])
        self.lbl_ram_v.config(text=specs["ram"])
        self.lbl_disk_v.config(text=specs["disk"])
        self.lbl_ip_v.config(text=specs["primary_ip"])
        for i in self.tree.get_children(): self.tree.delete(i)
        for nic in specs["nics"]: self.tree.insert("", "end", values=(nic["name"],nic["mac"],nic["ipv4"]))
        self.status.config(text=f"已更新於 {specs['detect_date']}")

    def _gather_record(self):
        nics_list = [dict(zip(("name","mac","ipv4"), self.tree.item(i,"values"))) for i in self.tree.get_children()]
        return {
            "Department": self.cmb_dept.get(), "UserName": self.ent_user.get(), "Ext": self.ent_ext.get(),
            "DetectDate": self.lbl_date_v.cget("text"), "ComputerName": self.lbl_name_v.cget("text"),
            "CPU": self.lbl_cpu_v.cget("text"), "RAM": self.lbl_ram_v.cget("text"),
            "Disk": self.lbl_disk_v.cget("text"), "PrimaryIP": self.lbl_ip_v.cget("text"),
            "NICsList": nics_list, "NICsJson": json.dumps(nics_list, ensure_ascii=False)
        }

    def export_csv_dialog(self):
        try:
            dt = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            cname = self.lbl_name_v.cget("text") or "UnknownHost"
            default_name = f"PC_Spec_{cname}_{dt}.csv"
            path = filedialog.asksaveasfilename(
                title="另存 CSV", defaultextension=".csv", initialfile=default_name,
                filetypes=[("CSV 檔案", "*.csv"), ("全部檔案", "*.*")]
            )
            if not path: return
            rows = [["使用部門", self.cmb_dept.get()],
                    ["使用者", self.ent_user.get()],
                    ["聯絡分機", self.ent_ext.get()],
                    [], ["偵測日期", self.lbl_date_v.cget("text")],
                    ["電腦名稱", self.lbl_name_v.cget("text")],
                    ["CPU 規格", self.lbl_cpu_v.cget("text")],
                    ["記憶體大小", self.lbl_ram_v.cget("text")],
                    ["硬碟大小", self.lbl_disk_v.cget("text")],
                    ["主要 IP", self.lbl_ip_v.cget("text")],
                    [], ["網卡名稱","MAC 位址","IPv4 位址"]]
            for iid in self.tree.get_children():
                rows.append(list(self.tree.item(iid,"values")))
            with open(path,"w",newline="",encoding="utf-8-sig") as f:
                csv.writer(f).writerows(rows)
            messagebox.showinfo("完成", f"CSV 已匯出：\n{path}")
        except Exception as e: messagebox.showerror("匯出失敗", str(e))

    # ===================== MSSQL =====================
    def _mssql_connect(self):
        ms = load_mssql_config()
        conn_str=(f"DRIVER={ms['driver']};SERVER={ms['server']};DATABASE={ms['database']};"
                  f"UID={ms['uid']};PWD={ms['pwd']};Encrypt={ms['encrypt']};"
                  f"TrustServerCertificate={ms['trust']};Connection Timeout={ms['timeout']};")
        return pyodbc.connect(conn_str)

    def upload_to_mssql(self):
        rec = self._gather_record(); ms = load_mssql_config()
        # 先抓軟體清單（新增/移除程式）
        try:
            sw_list = get_installed_software()
        except Exception:
            sw_list = []
        sw_count = len(sw_list)

        try:
            with self._mssql_connect() as conn:
                cur = conn.cursor()

                # --- PC_Specs UPSERT ---
                cur.execute(f"""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[{ms['table']}]') AND type='U')
BEGIN CREATE TABLE [dbo].[{ms['table']}](Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,ComputerName NVARCHAR(128) UNIQUE,CPU NVARCHAR(512),RAM NVARCHAR(64),
 Disk NVARCHAR(128),PrimaryIP NVARCHAR(64),NICsJson NVARCHAR(MAX),
 Department NVARCHAR(64),UserName NVARCHAR(128),Ext NVARCHAR(32)); END;""")

                cur.execute(f"""MERGE [dbo].[{ms['table']}] AS T
USING (VALUES (?,?,?,?,?,?,?,?,?,?,?,?)) AS S
(DetectDate,ComputerName,CPU,RAM,Disk,PrimaryIP,NICsJson,Department,UserName,Ext,R1,R2)
ON T.ComputerName=S.ComputerName
WHEN MATCHED THEN UPDATE SET T.DetectDate=S.DetectDate,T.CPU=S.CPU,T.RAM=S.RAM,T.Disk=S.Disk,
 T.PrimaryIP=S.PrimaryIP,T.NICsJson=S.NICsJson,T.Department=S.Department,T.UserName=S.UserName,T.Ext=S.Ext
WHEN NOT MATCHED THEN INSERT (DetectDate,ComputerName,CPU,RAM,Disk,PrimaryIP,NICsJson,Department,UserName,Ext)
 VALUES (S.DetectDate,S.ComputerName,S.CPU,S.RAM,S.Disk,S.PrimaryIP,S.NICsJson,S.Department,S.UserName,S.Ext);""",
                        (rec["DetectDate"],rec["ComputerName"],rec["CPU"],rec["RAM"],rec["Disk"],
                         rec["PrimaryIP"],rec["NICsJson"],rec["Department"],rec["UserName"],rec["Ext"],None,None))

                # --- User_Info INSERT ---
                cur.execute("""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[User_Info]') AND type='U')
BEGIN CREATE TABLE [dbo].[User_Info](Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,ComputerName NVARCHAR(128),Department NVARCHAR(64),UserName NVARCHAR(128),Ext NVARCHAR(32)); END;""")
                cur.execute("INSERT INTO [dbo].[User_Info](DetectDate,ComputerName,Department,UserName,Ext) VALUES (?,?,?,?,?)",
                            (rec["DetectDate"],rec["ComputerName"],rec["Department"],rec["UserName"],rec["Ext"]))

                # --- NIC_Info DELETE + INSERT ---
                cur.execute("""IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id=OBJECT_ID(N'[dbo].[NIC_Info]') AND type='U')
BEGIN CREATE TABLE [dbo].[NIC_Info](Id INT IDENTITY PRIMARY KEY,
 DetectDate DATETIME2,ComputerName NVARCHAR(128),NIC_Name NVARCHAR(256),MAC NVARCHAR(64),IPv4 NVARCHAR(64)); END;""")
                cur.execute("DELETE FROM [dbo].[NIC_Info] WHERE ComputerName=?", rec["ComputerName"])
                for nic in rec["NICsList"]:
                    cur.execute("INSERT INTO [dbo].[NIC_Info](DetectDate,ComputerName,NIC_Name,MAC,IPv4) VALUES (?,?,?,?,?)",
                                (rec["DetectDate"],rec["ComputerName"],nic["name"],nic["mac"],nic["ipv4"]))

                # --- Software_Inventory DELETE + INSERT（新增） ---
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

                cur.execute("DELETE FROM [dbo].[Software_Inventory] WHERE ComputerName=?", rec["ComputerName"])
                if sw_list:
                    params = [(rec["DetectDate"], rec["ComputerName"],
                               it["SoftName"], it["Version"], it["Publisher"],
                               it["InstallDate"], it["IsSystemComponent"], it["UninstallKey"]) for it in sw_list]
                    cur.fast_executemany = True
                    cur.executemany("""INSERT INTO [dbo].[Software_Inventory]
(DetectDate,ComputerName,SoftName,Version,Publisher,InstallDate,IsSystemComponent,UninstallKey)
VALUES (?,?,?,?,?,?,?,?)""", params)

                conn.commit()

            messagebox.showinfo("成功",
                f"PC_Specs → UPSERT\n"
                f"User_Info → INSERT\n"
                f"NIC_Info → 刷新後 INSERT\n"
                f"Software_Inventory → {sw_count} 筆（刪舊寫新）")
        except Exception as e:
            messagebox.showerror("上傳失敗", str(e))

    def query_user_info(self):
        """查詢當前 ComputerName 在 User_Info 的歷史紀錄。"""
        cname = self.lbl_name_v.cget("text")
        if not cname:
            messagebox.showinfo("提示", "目前沒有電腦名稱可查詢")
            return
        try:
            with self._mssql_connect() as conn:
                cur = conn.cursor()
                cur.execute("IF OBJECT_ID('dbo.User_Info','U') IS NULL SELECT 0 ELSE SELECT 1")
                if not cur.fetchone()[0]:
                    messagebox.showinfo("提示", "User_Info 資料表不存在")
                    return
                cur.execute("""
SELECT DetectDate, Department, UserName, Ext
FROM [dbo].[User_Info]
WHERE ComputerName = ?
ORDER BY DetectDate DESC
""", cname)
                rows = cur.fetchall()

            win = tk.Toplevel(self)
            win.title(f"{cname} 使用紀錄")
            tree = ttk.Treeview(win, columns=("dt", "dept", "user", "ext"), show="headings", height=12)
            tree.heading("dt",   text="日期")
            tree.heading("dept", text="部門")
            tree.heading("user", text="使用者")
            tree.heading("ext",  text="分機")
            tree.column("dt",   width=160)
            tree.column("dept", width=140)
            tree.column("user", width=200)
            tree.column("ext",  width=100)

            for r in rows:
                dt = r[0].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[0], datetime.datetime) else str(r[0])
                dept = r[1] or ""
                user = r[2] or ""
                ext  = r[3] or ""
                tree.insert("", "end", values=(dt, dept, user, ext))

            tree.pack(fill="both", expand=True, padx=10, pady=10)
        except Exception as e:
            messagebox.showerror("查詢失敗", str(e))

def main():
    ensure_default_config()
    app = SpecApp()
    app.mainloop()

if __name__ == "__main__":
    main()
