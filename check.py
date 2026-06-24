import os
import json
import re
import html
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime, timedelta
import subprocess
import requests

requests.packages.urllib3.disable_warnings()

def parse_form(data):
    action_match = re.search('action=[\'"]([^\'"]*)[\'"]', data)
    action = action_match.group(1) if action_match else ""
    
    form_data = {
        item.group(1): html.unescape(item.group(2))
        for item in re.finditer('name=[\'"]([^\'"]*)[\'"] value=[\'"]([^\'"]*)[\'"]', data)
    }
    return action, form_data

def auth(url, user, password, timeout=1200):
    def f(s, t):
        return s.post(
            f"{url}:3334/ui/login",
            json=dict(authType=1, username=user, password=password),
            verify=False,
            timeout=t,
        )

    s = requests.Session()
    s.verify = False

    r = f(s, timeout)
    if r.status_code == 400:
        r = f(s, timeout)
    if not r.ok:
        raise requests.exceptions.HTTPError(
            f"Ошибка первичной авторизации: Код {r.status_code}"
        )

    r = s.get(
        f"{url}/account/login?returnUrl=/#/authorization/landing", verify=False
    )
    while "<form" in r.text:
        form_action, form_data = parse_form(r.text)
        if form_action.startswith("/"):
            form_action = f"{url}{form_action}"
        r = s.post(form_action, data=form_data, verify=False, timeout=timeout)
    return s

class SiemApp(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Пупупуроверка источников")
        self.geometry("1050x800")
        self.configure(bg="#FFFFFF")

        self.excel_hosts = []
        self.siem_hosts_found = set()
        self.siem_raw_table_data = []
        self.all_downloaded_rows = []
        self.device_dict = {}

        self.load_csv_dictionary()

        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.style.configure(
            "TLabel", font=("Segoe UI", 10), background="#FFFFFF", foreground="#333333"
        )
        self.style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=30,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#333333",
            borderwidth=1,
            lightcolor="#E0E0E0"
        )
        self.style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background="#F5F5F5",
            foreground="#333333",
            relief="flat",
            padding=8,
        )
        self.style.map(
            "Treeview.Heading",
            background=[("active", "#E0E0E0")]
        )
        self.style.map(
            "Treeview", 
            background=[("selected", "#E1F5FE")],
            foreground=[("selected", "#0288D1")]
        )
        
        self.style.configure(
            "TScrollbar",
            background="#F5F5F5",
            troughcolor="#FFFFFF",
            arrowcolor="#333333",
            relief="flat"
        )

        main_container = tk.Frame(self, bg="#FFFFFF", padx=25, pady=25)
        main_container.pack(fill=tk.BOTH, expand=True)

        main_container.grid_columnconfigure(1, weight=1)
        main_container.grid_rowconfigure(9, weight=1)

        ttk.Label(main_container, text="URL (без порта):").grid(row=0, column=0, sticky="w", pady=6)
        self.ent_url = tk.Entry(
            main_container, font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333",
            highlightbackground="#E0E0E0", highlightcolor="#0288D1", highlightthickness=1, relief="flat"
        )
        self.ent_url.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=6, ipady=5)
        self.ent_url.insert(0, "https://")

        ttk.Label(main_container, text="Имя пользователя:").grid(row=1, column=0, sticky="w", pady=6)
        self.ent_user = tk.Entry(
            main_container, font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333",
            highlightbackground="#E0E0E0", highlightcolor="#0288D1", highlightthickness=1, relief="flat"
        )
        self.ent_user.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=6, ipady=5)

        ttk.Label(main_container, text="Пароль:").grid(row=2, column=0, sticky="w", pady=6)
        self.ent_pass = tk.Entry(
            main_container, show="*", font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333",
            highlightbackground="#E0E0E0", highlightcolor="#0288D1", highlightthickness=1, relief="flat"
        )
        self.ent_pass.grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=6, ipady=5)

        ttk.Label(main_container, text="Время ОТ (ДД-ММ-ГГГГ ЧЧ:ММ):").grid(row=3, column=0, sticky="w", pady=6)
        self.ent_from = tk.Entry(
            main_container, font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333",
            highlightbackground="#E0E0E0", highlightcolor="#0288D1", highlightthickness=1, relief="flat"
        )
        self.ent_from.grid(row=3, column=1, sticky="ew", padx=(10, 0), pady=6, ipady=5)

        ttk.Label(main_container, text="Время ДО (ДД-ММ-ГГГГ ЧЧ:ММ):").grid(row=4, column=0, sticky="w", pady=6)
        self.ent_to = tk.Entry(
            main_container, font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333",
            highlightbackground="#E0E0E0", highlightcolor="#0288D1", highlightthickness=1, relief="flat"
        )
        self.ent_to.grid(row=4, column=1, sticky="ew", padx=(10, 0), pady=6, ipady=5)

        now = datetime.now()
        one_hour_ago = now - timedelta(hours=1)
        fmt = "%d-%m-%Y %H:%M"
        self.ent_from.insert(0, one_hour_ago.strftime(fmt))
        self.ent_to.insert(0, now.strftime(fmt))

        ttk.Label(main_container, text="Действия:", font=("Segoe UI", 10, "bold")).grid(
            row=5, column=0, columnspan=2, sticky="w", pady=(15, 5)
        )
        
        siem_btn_frame = tk.Frame(main_container, bg="#FFFFFF")
        siem_btn_frame.grid(row=6, column=0, columnspan=2, pady=5, sticky="ew")
        siem_btn_frame.grid_columnconfigure(0, weight=1)

        self.btn_download = tk.Button(
            siem_btn_frame, text="1. Выгрузить данные из SIEM",
            command=self.start_download,
            bg="#0288D1", fg="#FFFFFF", activebackground="#0277BD", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=8, pady=8, cursor="hand2",
        )
        self.btn_download.grid(row=0, column=0, sticky="ew")

        action_frame = tk.Frame(main_container, bg="#FFFFFF")
        action_frame.grid(row=7, column=0, columnspan=2, pady=10, sticky="ew")
        action_frame.grid_columnconfigure(0, weight=1)
        action_frame.grid_columnconfigure(1, weight=1)

        self.btn_excel = tk.Button(
            action_frame, text="2. Загрузить Excel", command=self.load_excel,
            bg="#0288D1", fg="#FFFFFF", activebackground="#0277BD", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=8, pady=8, cursor="hand2",
        )
        self.btn_excel.grid(row=0, column=0, padx=(0, 5), sticky="ew")

        self.btn_check = tk.Button(
            action_frame, text="3. Проверить наличие событий", command=self.check_events,
            bg="#0288D1", fg="#FFFFFF", activebackground="#0277BD", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=8, pady=8, cursor="hand2", state=tk.DISABLED,
        )
        self.btn_check.grid(row=0, column=1, padx=(5, 0), sticky="ew")

        self.btn_export = tk.Button(
            main_container, text="4. Экспорт итогового отчета в Excel", command=self.export_to_excel,
            bg="#333333", fg="#FFFFFF", activebackground="#222222", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=8, pady=8, cursor="hand2", state=tk.DISABLED,
        )
        self.btn_export.grid(row=8, column=0, columnspan=2, pady=5, sticky="ew")

        table_frame = tk.Frame(main_container, bg="#FFFFFF")
        table_frame.grid(row=9, column=0, columnspan=2, pady=(15, 0), sticky="nsew")
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        columns = ("hostname", "count", "tags", "status", "description")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        self.tree.heading("hostname", text="event_src.hostname")
        self.tree.heading("count", text="Количество")
        self.tree.heading("tags", text="Теги")
        self.tree.heading("status", text="Статус")
        self.tree.heading("description", text="Описание станции")

        self.tree.column("hostname", width=200, anchor="w")
        self.tree.column("count", width=100, anchor="center")
        self.tree.column("tags", width=180, anchor="w")
        self.tree.column("status", width=130, anchor="center")
        self.tree.column("description", width=290, anchor="w")

        self.tree.tag_configure("match", background="#E8F5E9")
        self.tree.tag_configure("mismatch", background="#FFEBEE")

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview, style="TScrollbar")
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        self.tree.bind("<Button-1>", self.on_header_click)

    def load_csv_dictionary(self):
        csv_path = "dict.csv"
        if os.path.exists(csv_path):
            try:
                with open(csv_path, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if line and ";" in line:
                            mask, description = line.split(";", 1)
                            self.device_dict[mask.strip().lower()] = description.strip()
            except Exception as e:
                messagebox.showwarning("Словарь", f"Не удалось полностью прочесть dict.csv:\n{e}")

    def get_description_by_hostname(self, hostname):
        hostname_lower = hostname.lower()
        for mask, desc in self.device_dict.items():
            if mask in hostname_lower:
                return desc
        return "Неизвестный тип"

    def get_mask_order_by_hostname(self, hostname):
        hostname_lower = hostname.lower()
        sorted_masks = sorted(self.device_dict.keys())
        for idx, mask in enumerate(sorted_masks):
            if mask in hostname_lower:
                return idx
        return len(sorted_masks)

    def dt_to_timestamp(self, dt_str):
        try:
            dt = datetime.strptime(dt_str.strip(), "%d-%m-%Y %H:%M")
            return int(dt.timestamp())
        except ValueError:
            return None

    def start_download(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.siem_hosts_found.clear()
        self.siem_raw_table_data.clear()
        self.all_downloaded_rows.clear()
        url = self.ent_url.get().strip().rstrip("/")
        user = self.ent_user.get().strip()
        password = self.ent_pass.get().strip()
        ts_from = self.dt_to_timestamp(self.ent_from.get())
        ts_to = self.dt_to_timestamp(self.ent_to.get())
        if not url or not user or not password:
            messagebox.showerror("Ошибка", "Заполните параметры авторизации!")
            return
        if ts_from is None or ts_to is None:
            messagebox.showerror("Ошибка", "Неверный формат даты! Используйте ДД-ММ-ГГГГ ЧЧ:ММ")
            return
        self.btn_download.config(text="Загрузка...", state=tk.DISABLED, bg="#CCCCCC")
        self.update_idletasks()
        try:
            session = auth(url, user, password)
            api_url = f"{url}/api/events/v3/events/aggregation"
            headers = {"Content-Type": "application/json"}

            optimized_pdql = (
                'filter(event_src.hostname != "null") | '
                'select(time, event_src.host, text) | '
                'sort(time desc) | '
                'group(key: [event_src.hostname, tag], agg: COUNT(*) as Cnt) | '
                'sort(Cnt desc) | '
                'limit(50000)'
            )
            payload = {
                "filter": optimized_pdql,
                "timeFrom": ts_from,
                "timeTo": ts_to,
            }
            response = session.post(api_url, json=payload, headers=headers, verify=False)
            if not response.ok:
                raise requests.exceptions.HTTPError(f"Ошибка агрегации данных: Код {response.status_code}\n{response.text}")
            
            res_data = response.json()
            rows = res_data.get("rows", [])
            if not rows:
                messagebox.showinfo("Результат", "Нет данных в SIEM.")
                return

            hosts_accumulator = {}

            for row in rows:
                groups = row.get("groups", [])
                values = row.get("values", [])
                
                if not groups or groups is None or len(groups) < 2 or not values or values is None or len(values) == 0:
                    continue
                
                hostname = str(groups[0])
                tag_name = str(groups[1]).replace(";", ",")
                event_count = int(float(values[0]))

                if not hostname or hostname == "null" or hostname == "None":
                    continue

                hostname_lower = hostname.lower()
                self.siem_hosts_found.add(hostname_lower)

                if hostname not in hosts_accumulator:
                    hosts_accumulator[hostname] = {
                        "total_count": 0,
                        "tags_set": set()
                    }

                hosts_accumulator[hostname]["total_count"] += event_count
                if tag_name and tag_name != "null" and tag_name != "None":
                    if "," in tag_name:
                        for sub_tag in tag_name.split(","):
                            if sub_tag.strip():
                                hosts_accumulator[hostname]["tags_set"].add(sub_tag.strip())
                    else:
                        hosts_accumulator[hostname]["tags_set"].add(tag_name.strip())

            inserted_count = 0
            for hostname, data in hosts_accumulator.items():
                total_host_count = data["total_count"]
                
                unique_tags = sorted(list(data["tags_set"]))
                clean_tags_display = " / ".join(unique_tags) if unique_tags else "—"

                if total_host_count >= 1000:
                    formatted_count = f"{total_host_count // 1000:,}".replace(",", " ") + " тыс."
                else:
                    formatted_count = str(total_host_count)

                device_desc = self.get_description_by_hostname(hostname)
                row_data = {
                    "hostname": hostname,
                    "count_raw": total_host_count,
                    "count_fmt": formatted_count,
                    "tags": clean_tags_display,
                    "status": "Загружено",
                    "desc": device_desc
                }
                self.all_downloaded_rows.append(row_data)
                inserted_count += 1

            self.apply_filter()
            messagebox.showinfo("Успех", f"Успешно загружено и обработано хостов: {inserted_count}")
            if self.excel_hosts:
                self.btn_check.config(state=tk.NORMAL)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Сбой при выгрузке данных:\n{str(e)}")
        finally:
            self.btn_download.config(text="1. Выгрузить данные из SIEM", state=tk.NORMAL, bg="#0288D1")

    def load_excel(self):
        file_path = filedialog.askopenfilename(
            title="Выберите файл Excel",
            filetypes=[("Excel Files", "*.xlsx;*.xls;*.xlsm")],
        )
        if not file_path:
            return
        file_path_clean = os.path.normpath(file_path)
        file_path_ps = file_path_clean.replace("\\", "\\\\")
        self.btn_excel.config(text="Чтение Excel...", state=tk.DISABLED, bg="#CCCCCC")
        self.update_idletasks()
        ps_script = f"""
        try {{
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $workbook = $excel.Workbooks.Open("{file_path_ps}")
            $sheet = $workbook.Sheets.Item("Источники")
            $row = 4
            $col = 3
            $hosts = @()
            while ($true) {{
                $val = $sheet.Cells.Item($row, $col).Text
                if ([string]::IsNullOrWhiteSpace($val)) {{ break }}
                $hosts += $val.Trim()
                $row++
            }}
            $workbook.Close($false)
            $excel.Quit()
            $hosts | ConvertTo-Json -Compress
        }} finally {{
            if ($excel) {{
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
            }}
        }}
        """
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            process = subprocess.Popen(
                ["powershell", "-NoProfile", "-Command", ps_script],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="cp866",
                startupinfo=startupinfo,
            )
            stdout, stderr = process.communicate()
            if process.returncode != 0:
                raise Exception(stderr.strip())
            output = stdout.strip()
            if not output:
                self.excel_hosts = []
            elif output.startswith("["):
                self.excel_hosts = json.loads(output)
            else:
                self.excel_hosts = [json.loads(output)] if output.startswith('"') else [output]
            self.excel_hosts = [str(h).strip() for h in self.excel_hosts if h]
            messagebox.showinfo(
                "Успех",
                f"Из листа 'Источники' успешно загружено хостов: {len(self.excel_hosts)}",
            )
            if self.siem_hosts_found:
                self.btn_check.config(state=tk.NORMAL)
        except Exception as e:
            messagebox.showerror(
                "Ошибка Excel",
                f"Не удалось прочитать Excel (проверьте лист 'Источники'):\n{str(e)}",
            )
        finally:
            self.btn_excel.config(text="2. Загрузить Excel", state=tk.NORMAL, bg="#0288D1")

    def check_events(self):
        if not self.excel_hosts:
            messagebox.showwarning("Внимание", "Список хостов из Excel пуст.")
            return
        excel_hosts_lower = [h.lower() for h in self.excel_hosts]
        for r in self.all_downloaded_rows:
            if r["hostname"].lower() in excel_hosts_lower:
                r["status"] = "Есть события (В файле)"
            else:
                r["status"] = "Есть события (Нет в файле)"
        match_count = len([r for r in self.all_downloaded_rows if "В файле" in r["status"]])
        mismatch_count = 0
        for host in self.excel_hosts:
            if host.lower() not in self.siem_hosts_found:
                device_desc = self.get_description_by_hostname(host)
                row_data = {
                    "hostname": host,
                    "count_raw": 0,
                    "count_fmt": "0",
                    "tags": "—",
                    "status": "Нет событий",
                    "desc": device_desc
                }
                self.all_downloaded_rows.append(row_data)
                mismatch_count += 1
        self.apply_filter()
        messagebox.showinfo(
            "Проверка завершена",
            f"Всего хостов в Excel: {len(self.excel_hosts)}\n"
            f"Совпали (есть события): {match_count}\n"
            f"Отсутствуют в SIEM: {mismatch_count}",
        )
        self.btn_export.config(state=tk.NORMAL)

    def apply_filter(self, host_filter=None, tag_filter=None):
        for item in self.tree.get_children():
            self.tree.delete(item)
        filtered_rows = []
        for r in self.all_downloaded_rows:
            if host_filter and host_filter != "Все":
                if host_filter.lower() not in r["hostname"].lower():
                    continue
            if tag_filter and tag_filter != "Все":
                r_tags = [t.strip().lower() for t in r["tags"].split(",")]
                if tag_filter.lower() not in r_tags:
                    continue
            filtered_rows.append(r)
        filtered_rows.sort(key=lambda x: (self.get_mask_order_by_hostname(x["hostname"]), x["hostname"].lower()))
        for r in filtered_rows:
            row_tag = "match" if "Есть события" in r["status"] or r["status"] == "Загружено" else "mismatch"
            self.tree.insert(
                "",
                tk.END,
                values=(r["hostname"], r["count_fmt"], r["tags"], r["status"], r["desc"]),
                tags=(row_tag,)
            )

    def on_header_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "heading":
            return
        column_id = self.tree.identify_column(event.x)
        column_name = self.tree.column(column_id, "id")
        menu = tk.Menu(self, tearoff=0, font=("Segoe UI", 10), bg="#FFFFFF", fg="#333333", activebackground="#E1F5FE", activeforeground="#0288D1")
        menu.add_command(label="[ Показать все ]", command=lambda: self.apply_filter())
        menu.add_separator()
        if column_name == "hostname":
            if self.device_dict:
                for mask in sorted(self.device_dict.keys()):
                    display_mask = mask.upper()
                    menu.add_command(
                        label=f"Маска: {display_mask} ({self.device_dict[mask]})", 
                        command=lambda m=mask: self.apply_filter(host_filter=m)
                    )
            else:
                menu.add_command(label="Словарь dict.csv пуст или не найден", state=tk.DISABLED)
        elif column_name == "tags":
            all_tags = set()
            for r in self.all_downloaded_rows:
                for t in r["tags"].split(","):
                    if t.strip() and t.strip() != "—":
                        all_tags.add(t.strip())
            if all_tags:
                for tag in sorted(list(all_tags)):
                    menu.add_command(
                        label=f"Тег: {tag}", 
                        command=lambda t=tag: self.apply_filter(tag_filter=t)
                    )
            else:
                menu.add_command(label="Нет доступных тегов", state=tk.DISABLED)
        else:
            return
        menu.post(event.x_root, event.y_root)

    def export_to_excel(self):
        save_path = filedialog.asksaveasfilename(
            title="Сохранить отчет CSV",
            defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv")],
        )
        if not save_path:
            return
        save_path_clean = os.path.normpath(save_path)
        self.btn_export.config(text="Экспорт...", state=tk.DISABLED, bg="#CCCCCC")
        self.update_idletasks()
        try:
            lines = []
            lines.append("event_src.hostname;Количество;Теги;Статус событий;Описание станции")
            for item in self.tree.get_children():
                val = self.tree.item(item)["values"]
                cleaned_vals = []
                for x in val:
                    s = str(x).replace("\n", " ").replace("\r", " ")
                    if ";" in s or '"' in s:
                        s = s.replace('"', '""')
                        s = f'"{s}"'
                    cleaned_vals.append(s)
                lines.append(";".join(cleaned_vals))
            csv_content = "\n".join(lines)
            with open(save_path_clean, "w", encoding="utf-8-sig") as f:
                f.write(csv_content)
            messagebox.showinfo("Успех", f"Отчет сохранен в CSV:\n{save_path_clean}")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта", f"Не удалось сформировать CSV:\n{str(e)}")
        finally:
            self.btn_export.config(text="4. Экспорт итогового отчета в Excel", state=tk.NORMAL, bg="#333333")

if __name__ == "__main__":
    app = SiemApp()
    app.mainloop()