import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
import os
import sys
import threading
import time

# ----------- Configuración de estilos mejorados -----------
BG_COLOR = "#2c3e50"
SECONDARY_BG = "#34495e"
BTN_COLOR = "#3498db"
BTN_HOVER = "#2980b9"
SUCCESS_COLOR = "#27ae60"
ERROR_COLOR = "#e74c3c"
TEXT_COLOR = "#ecf0f1"
ACCENT_COLOR = "#f39c12"
FONT = ("Segoe UI", 11)
TITLE_FONT = ("Segoe UI", 20, "bold")


def resource_path(relative_path: str) -> str:
    try:
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


class ExcelUnadApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("UNAD Automatizador de Excel v2.0")
        self.center_window(700, 700)
        self.configure(bg=BG_COLOR)
        self.resizable(False, False)

        self.excel_path = ""
        self.driver_path = resource_path("msedgedriver.exe")

        self.create_widgets()

    def center_window(self, width: int, height: int):
        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")

    def create_widgets(self):
        main_frame = tk.Frame(self, bg=BG_COLOR)
        main_frame.pack(expand=True, fill="both", padx=30, pady=20)

        header_frame = tk.Frame(main_frame, bg=SECONDARY_BG, relief="raised", bd=2)
        header_frame.pack(fill="x", pady=(0, 30))

        tk.Label(
            header_frame,
            text="🎯 UNAD Excel Automatizador",
            font=TITLE_FONT,
            bg=SECONDARY_BG,
            fg=ACCENT_COLOR
        ).pack(pady=20)

        file_frame = tk.LabelFrame(
            main_frame,
            text=" 📁 Selección de Archivo ",
            font=("Segoe UI", 10, "bold"),
            bg=BG_COLOR,
            fg=TEXT_COLOR
        )
        file_frame.pack(fill="x", pady=(0, 20))

        self.btn_select = tk.Button(
            file_frame,
            text="📂 Seleccionar archivo Excel",
            font=FONT,
            bg=BTN_COLOR,
            fg="white",
            activebackground=BTN_HOVER,
            relief="flat",
            bd=0,
            command=self.select_excel,
            cursor="hand2"
        )
        self.btn_select.pack(pady=15)

        self.lbl_path = tk.Label(
            file_frame,
            text="📄 Ningún archivo seleccionado",
            font=FONT,
            bg=BG_COLOR,
            fg="#95a5a6"
        )
        self.lbl_path.pack(pady=(0, 15))

        process_frame = tk.LabelFrame(
            main_frame,
            text=" ⚙️ Procesamiento ",
            font=("Segoe UI", 10, "bold"),
            bg=BG_COLOR,
            fg=TEXT_COLOR
        )
        process_frame.pack(fill="both", expand=True, pady=(0, 20))

        self.btn_start = tk.Button(
            process_frame,
            text="🚀 Iniciar procesamiento",
            font=("Segoe UI", 12, "bold"),
            bg=SUCCESS_COLOR,
            fg="white",
            activebackground="#2ecc71",
            relief="flat",
            bd=0,
            state="disabled",
            command=self.start_process_thread,
            cursor="hand2"
        )
        self.btn_start.pack(pady=20)

        progress_frame = tk.Frame(process_frame, bg=BG_COLOR)
        progress_frame.pack(fill="x", padx=20, pady=(0, 10))

        tk.Label(
            progress_frame,
            text="Progreso:",
            font=FONT,
            bg=BG_COLOR,
            fg=TEXT_COLOR
        ).pack(anchor="w")

        self.progress = ttk.Progressbar(
            progress_frame,
            orient="horizontal",
            length=500,
            mode="determinate"
        )
        self.progress.pack(fill="x", pady=(5, 5))

        self.progress_label = tk.Label(
            progress_frame,
            text="0% (0/0)",
            font=("Segoe UI", 10, "bold"),
            bg=BG_COLOR,
            fg=TEXT_COLOR
        )
        self.progress_label.pack()

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "TProgressbar",
            troughcolor=SECONDARY_BG,
            background=SUCCESS_COLOR,
            borderwidth=0,
            relief="flat"
        )

        self.status = tk.Label(
            process_frame,
            text="⏳ Esperando archivo...",
            font=FONT,
            bg=BG_COLOR,
            fg="#95a5a6"
        )
        self.status.pack(pady=10)

        # ---------------- LOG PANEL ----------------
        log_frame = tk.LabelFrame(
            process_frame,
            text=" 📜 Registro del Proceso ",
            font=("Segoe UI", 10, "bold"),
            bg=BG_COLOR,
            fg=TEXT_COLOR
        )
        log_frame.pack(fill="both", expand=True, padx=20, pady=10)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=12,
            bg="#1e272e",
            fg="#dcdde1",
            font=("Consolas", 11),
            wrap="word",
            state="disabled"
        )
        self.log_text.pack(fill="both", expand=True, padx=5, pady=5)

    def write_log(self, message: str, color=TEXT_COLOR):
        self.log_text.config(state="normal")
        self.log_text.insert(tk.END, message + "\n", ("color",))
        self.log_text.tag_config("color", foreground=color)
        self.log_text.see(tk.END)
        self.log_text.config(state="disabled")
        self.update_idletasks()

    def select_excel(self):
        path = filedialog.askopenfilename(
            title="Selecciona tu archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )
        if path:
            self.excel_path = path
            self.lbl_path.config(text=f"📄 {os.path.basename(path)}", fg=SUCCESS_COLOR)
            self.btn_start.config(state="normal", bg=SUCCESS_COLOR)
            self.status.config(text="✅ Archivo cargado correctamente", fg=SUCCESS_COLOR)
        else:
            self.lbl_path.config(text="📄 Ningún archivo seleccionado", fg="#95a5a6")
            self.btn_start.config(state="disabled")
            self.status.config(text="⏳ Esperando archivo...", fg="#95a5a6")

    def start_process_thread(self):
        t = threading.Thread(target=self.process_excel)
        t.daemon = True
        t.start()

    def process_excel(self):
        self.btn_start.config(state="disabled", bg="#95a5a6")
        self.btn_select.config(state="disabled")
        self.status.config(text="🚀 Iniciando procesamiento...", fg=ACCENT_COLOR)
        self.progress["value"] = 0
        self.write_log("🚀 Iniciando procesamiento...")

        # Validar driver
        if not os.path.exists(self.driver_path):
            self.status.config(text="❌ No se encontró msedgedriver.exe", fg=ERROR_COLOR)
            messagebox.showerror(
                "Driver no encontrado",
                "No se encontró 'msedgedriver.exe'. Colócalo en la carpeta del programa."
            )
            self.btn_start.config(state="normal", bg=SUCCESS_COLOR)
            self.btn_select.config(state="normal")
            return

        try:
            # Leer Excel y normalizar columnas
            df = pd.read_excel(self.excel_path)
            df.columns = df.columns.str.strip().str.lower()
            column_mapping = {
                'documento': 'Documento',
                'cedula': 'Documento',
                'cc': 'Documento',
                'identificacion': 'Documento',
                'celular': 'Celular',
                'telefono': 'Celular',
                'movil': 'Celular',
                'correo': 'correo',
                'email': 'correo',
                'mail': 'correo'
            }
            for old, new in column_mapping.items():
                if old in df.columns:
                    df.rename(columns={old: new}, inplace=True)

            for col in ['Documento', 'Celular', 'correo']:
                if col not in df.columns:
                    df[col] = ""

            df['Documento'] = df['Documento'].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
            df['Celular'] = df['Celular'].astype(str)
            df['correo'] = df['correo'].astype(str)

            total = len(df)
            self.progress["maximum"] = max(total, 1)

            encontrados = 0
            no_encontrados = []

            # Iniciar navegador
            options = EdgeOptions()
            options.add_argument("--start-maximized")
            service = EdgeService(executable_path=self.driver_path)
            driver = webdriver.Edge(service=service, options=options)
            self.write_log("✅ Navegador iniciado correctamente...", SUCCESS_COLOR)

            # Login manual
            driver.get("https://campus0d.unad.edu.co/campus/index.php")
            messagebox.showinfo("🔐 Login Manual", "Inicia sesión manualmente y luego haz clic en 'Aceptar'.")
            driver.get("https://campus0d.unad.edu.co/campus/miscursos.php")
            time.sleep(3)

            # Intentar entrar a SAI > Personas
            try:
                driver.find_element(By.LINK_TEXT, "SAI").click()
            except:
                messagebox.showwarning("⚠️", "No se encontró el enlace 'SAI'. Haz clic manualmente.")
            time.sleep(3)
            try:
                driver.find_element(By.LINK_TEXT, "Personas").click()
            except:
                messagebox.showwarning("⚠️", "No se encontró 'Personas'. Haz clic manualmente.")
            time.sleep(3)

            # Procesar registros
            for idx, row in df.iterrows():
                cedula = str(row.get('Documento', '')).strip()
                if not cedula or cedula.lower() == 'nan':
                    continue

                self.progress["value"] = idx + 1
                percent = int(((idx + 1) / total) * 100)
                self.progress_label.config(text=f"{percent}% ({idx+1}/{total})")
                self.update_idletasks()

                msg = f"[{idx+1}/{total}] Buscando cédula: {cedula}"
                print(msg)
                self.write_log(msg, ACCENT_COLOR)
                self.status.config(text=msg, fg=ACCENT_COLOR)

                driver.get("https://aurea2.unad.edu.co/sai/unadpersonas.php")
                time.sleep(2)

                try:
                    campo_doc = driver.find_element(By.ID, 'unad11doc')
                    campo_doc.clear()
                    campo_doc.send_keys(cedula)
                    campo_doc.send_keys(Keys.ENTER)
                    time.sleep(3)

                    celular = "No encontrado"
                    correo = "No encontrado"

                    try:
                        val = driver.find_element(By.ID, 'unad11telefono').get_attribute('value')
                        if val: celular = val
                    except: pass
                    try:
                        val = driver.find_element(By.ID, 'unad11correo').get_attribute('value')
                        if val: correo = val
                    except: pass
                    try:
                        if correo == "No encontrado":
                            val = driver.find_element(By.ID, 'unad11correonotifica').get_attribute('value')
                            if val: correo = val
                    except: pass

                    df.at[idx, 'Celular'] = celular
                    df.at[idx, 'correo'] = correo

                    if celular != "No encontrado" or correo != "No encontrado":
                        encontrados += 1
                        ok_msg = f"   → ✅ Celular: {celular} | Correo: {correo}"
                        print(ok_msg)
                        self.write_log(ok_msg, SUCCESS_COLOR)
                    else:
                        no_encontrados.append(cedula)
                        err_msg = f"   → ❌ No se encontró información para {cedula}"
                        print(err_msg)
                        self.write_log(err_msg, ERROR_COLOR)

                except:
                    df.at[idx, 'Celular'] = "No encontrado"
                    df.at[idx, 'correo'] = "No encontrado"
                    no_encontrados.append(cedula)
                    self.write_log(f"   → ❌ Error procesando {cedula}", ERROR_COLOR)
                    continue

            salida = os.path.join(os.path.dirname(self.excel_path), "Pendientes_COMPLETADO.xlsx")
            df.to_excel(salida, index=False)

            try: driver.quit()
            except: pass

            resumen = (
                f"\n========== 📊 RESUMEN ==========\n"
                f"   Total registros: {total}\n"
                f"   Encontrados: {encontrados}\n"
                f"   No encontrados: {len(no_encontrados)}\n"
                f"Archivo guardado como: {os.path.basename(salida)}\n"
                f"================================\n"
            )
            print(resumen)
            self.write_log(resumen, ACCENT_COLOR)
            self.status.config(text="🎉 ¡Proceso terminado exitosamente!", fg=SUCCESS_COLOR)
            messagebox.showinfo("📊 Resumen", resumen)

        except Exception as err:
            self.status.config(text=f"❌ Error: {str(err)}", fg=ERROR_COLOR)
            self.write_log(f"❌ Error: {err}", ERROR_COLOR)
            messagebox.showerror("Error", str(err))
        finally:
            self.btn_start.config(state="normal", bg=SUCCESS_COLOR)
            self.btn_select.config(state="normal")
            self.progress["value"] = 0
            self.progress_label.config(text="0% (0/0)")


if __name__ == "__main__":
    app = ExcelUnadApp()
    app.mainloop()
