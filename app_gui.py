import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import subprocess
import threading
import sys
import os


class AdminPanelBPS:
    def __init__(self, root):
        self.root = root
        self.root.title("Panel Kontrol Admin - Chatbot RAG BPS")
        self.root.geometry("680x480")
        self.root.resizable(False, False)
        self.process = None

        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        self.env_path = os.path.join(self.base_dir, ".env")
        self.doc_dir = os.path.join(self.base_dir, "dokumen")
        venv_python = os.path.join(self.base_dir, ".venv", "Scripts", "python.exe")
        self.python_exe = venv_python if os.path.exists(venv_python) else sys.executable

        # Header Status
        header_frame = tk.Frame(root, bg="#f0f2f5", pady=10)
        header_frame.pack(fill="x")
        self.status_label = tk.Label(
            header_frame,
            text="● STATUS BOT: MATI",
            font=("Segoe UI", 12, "bold"),
            fg="#dc3545",
            bg="#f0f2f5",
        )
        self.status_label.pack()

        # Notebook (Tab)
        notebook = ttk.Notebook(root)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        # --- TAB 1: KONTROL & LOG ---
        tab_control = tk.Frame(notebook)
        notebook.add(tab_control, text="  Kontrol Bot & Log  ")

        btn_frame = tk.Frame(tab_control)
        btn_frame.pack(pady=10)

        self.btn_start = tk.Button(
            btn_frame,
            text="▶ Jalankan Bot",
            width=16,
            bg="#28a745",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            command=self.start_bot,
        )
        self.btn_start.grid(row=0, column=0, padx=5)

        self.btn_stop = tk.Button(
            btn_frame,
            text="■ Matikan Bot",
            width=16,
            bg="#dc3545",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            state=tk.DISABLED,
            command=self.stop_bot,
        )
        self.btn_stop.grid(row=0, column=1, padx=5)

        self.btn_clear = tk.Button(
            btn_frame,
            text="Bersihkan Log",
            width=14,
            font=("Segoe UI", 10),
            command=self.clear_log,
        )
        self.btn_clear.grid(row=0, column=2, padx=5)

        self.log_area = scrolledtext.ScrolledText(
            tab_control,
            width=78,
            height=18,
            font=("Consolas", 9),
            state=tk.DISABLED,
            bg="#1e1e1e",
            fg="#e0e0e0",
        )
        self.log_area.pack(padx=10, pady=5)

        # --- TAB 2: DOKUMEN PEDOMAN ---
        tab_docs = tk.Frame(notebook)
        notebook.add(tab_docs, text="  Dokumen Pedoman  ")

        doc_btn_frame = tk.Frame(tab_docs)
        doc_btn_frame.pack(pady=10)

        tk.Button(
            doc_btn_frame,
            text="📂 Buka Folder Dokumen",
            width=22,
            font=("Segoe UI", 10),
            command=self.open_doc_folder,
        ).grid(row=0, column=0, padx=5)

        tk.Button(
            doc_btn_frame,
            text="🔄 Refresh Daftar",
            width=16,
            font=("Segoe UI", 10),
            command=self.refresh_doc_list,
        ).grid(row=0, column=1, padx=5)

        self.btn_ingest = tk.Button(
            doc_btn_frame,
            text="⚙ Proses Ulang PDF (Ingest)",
            width=24,
            bg="#007bff",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            command=self.run_ingest,
        )
        self.btn_ingest.grid(row=0, column=2, padx=5)

        tk.Label(
            tab_docs,
            text="Daftar file PDF di folder dokumen/:",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", padx=15)
        self.doc_listbox = tk.Listbox(tab_docs, width=88, height=14, font=("Segoe UI", 10))
        self.doc_listbox.pack(padx=15, pady=5)
        self.refresh_doc_list()

        # --- TAB 3: PENGATURAN API & TOKEN ---
        tab_settings = tk.Frame(notebook)
        notebook.add(tab_settings, text="  Pengaturan API & Token  ")

        form_frame = tk.Frame(tab_settings, padx=20, pady=20)
        form_frame.pack(fill="both")

        tk.Label(
            form_frame,
            text="GEMINI_API_KEY (Ganti jika kuota harian habis):",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        self.entry_gemini = tk.Entry(form_frame, width=72, font=("Consolas", 10))
        self.entry_gemini.pack(anchor="w", pady=(2, 15))

        tk.Label(
            form_frame,
            text="TELEGRAM_BOT_TOKEN:",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        self.entry_telegram = tk.Entry(form_frame, width=72, font=("Consolas", 10))
        self.entry_telegram.pack(anchor="w", pady=(2, 15))

        tk.Button(
            form_frame,
            text="💾 Simpan Pengaturan (.env)",
            bg="#28a745",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            padx=15,
            pady=5,
            command=self.save_env,
        ).pack(anchor="w")

        tk.Label(
            form_frame,
            text="Catatan: Jika bot sedang aktif, matikan dan jalankan ulang bot setelah menyimpan pengaturan baru.",
            font=("Segoe UI", 9, "italic"),
            fg="#555",
        ).pack(anchor="w", pady=10)

        self.load_env()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def write_log(self, text):
        self.log_area.config(state=tk.NORMAL)
        self.log_area.insert(tk.END, text)
        self.log_area.see(tk.END)
        self.log_area.config(state=tk.DISABLED)

    def clear_log(self):
        self.log_area.config(state=tk.NORMAL)
        self.log_area.delete("1.0", tk.END)
        self.log_area.config(state=tk.DISABLED)

    def stream_output(self, process, on_finish=None):
        for line in iter(process.stdout.readline, ""):
            self.root.after(0, self.write_log, line)
        process.stdout.close()
        process.wait()
        if on_finish:
            self.root.after(0, on_finish)

    def start_bot(self):
        if self.process is not None:
            return
        self.write_log("=== Menyalakan Bot Telegram BPS ===\n")
        self.status_label.config(text="● STATUS BOT: AKTIF (Berjalan)", fg="#28a745")
        self.btn_start.config(state=tk.DISABLED)
        self.btn_stop.config(state=tk.NORMAL)
        self.btn_ingest.config(state=tk.DISABLED)

        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"
        self.process = subprocess.Popen(
            [self.python_exe, "bot.py"],
            cwd=self.base_dir,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            env=env,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )
        threading.Thread(
            target=self.stream_output,
            args=(self.process, self.bot_stopped_callback),
            daemon=True,
        ).start()

    def bot_stopped_callback(self):
        self.process = None
        self.status_label.config(text="● STATUS BOT: MATI", fg="#dc3545")
        self.btn_start.config(state=tk.NORMAL)
        self.btn_stop.config(state=tk.DISABLED)
        self.btn_ingest.config(state=tk.NORMAL)
        self.write_log("=== Bot Berhenti ===\n")

    def stop_bot(self):
        if self.process:
            self.process.terminate()

    def open_doc_folder(self):
        os.makedirs(self.doc_dir, exist_ok=True)
        if os.name == "nt":
            os.startfile(self.doc_dir)

    def refresh_doc_list(self):
        self.doc_listbox.delete(0, tk.END)
        if os.path.exists(self.doc_dir):
            files = [f for f in os.listdir(self.doc_dir) if f.lower().endswith(".pdf")]
            if not files:
                self.doc_listbox.insert(tk.END, "(Belum ada file PDF di folder dokumen/)")
            for f in sorted(files):
                size_mb = os.path.getsize(os.path.join(self.doc_dir, f)) / (1024 * 1024)
                self.doc_listbox.insert(tk.END, f"📄 {f}  ({size_mb:.2f} MB)")

    def run_ingest(self):
        if self.process is not None:
            messagebox.showwarning("Peringatan", "Matikan bot terlebih dahulu sebelum memproses ulang dokumen.")
            return
        self.write_log("=== Memulai Proses Ingest Dokumen PDF ===\n")
        self.btn_start.config(state=tk.DISABLED)
        self.btn_ingest.config(state=tk.DISABLED)

        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"
        ingest_proc = subprocess.Popen(
            [self.python_exe, "ingest.py"],
            cwd=self.base_dir,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            env=env,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )
        threading.Thread(
            target=self.stream_output,
            args=(ingest_proc, self.ingest_finished_callback),
            daemon=True,
        ).start()

    def ingest_finished_callback(self):
        self.btn_start.config(state=tk.NORMAL)
        self.btn_ingest.config(state=tk.NORMAL)
        self.write_log("=== Proses Ingest Selesai ===\n")
        messagebox.showinfo("Selesai", "Dokumen pedoman berhasil diperbarui ke database!")

    def load_env(self):
        if not os.path.exists(self.env_path):
            return
        with open(self.env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line.startswith("GEMINI_API_KEY="):
                    self.entry_gemini.insert(0, line.split("=", 1)[1].strip())
                elif line.startswith("TELEGRAM_BOT_TOKEN="):
                    self.entry_telegram.insert(0, line.split("=", 1)[1].strip())

    def save_env(self):
        new_gemini = self.entry_gemini.get().strip()
        new_telegram = self.entry_telegram.get().strip()
        lines = []
        found_gemini = False
        found_telegram = False

        if os.path.exists(self.env_path):
            with open(self.env_path, "r", encoding="utf-8") as f:
                for line in f:
                    if line.strip().startswith("GEMINI_API_KEY="):
                        lines.append(f"GEMINI_API_KEY={new_gemini}\n")
                        found_gemini = True
                    elif line.strip().startswith("TELEGRAM_BOT_TOKEN="):
                        lines.append(f"TELEGRAM_BOT_TOKEN={new_telegram}\n")
                        found_telegram = True
                    else:
                        lines.append(line)

        if not found_gemini:
            lines.append(f"GEMINI_API_KEY={new_gemini}\n")
        if not found_telegram:
            lines.append(f"TELEGRAM_BOT_TOKEN={new_telegram}\n")

        with open(self.env_path, "w", encoding="utf-8") as f:
            f.writelines(lines)

        messagebox.showinfo("Tersimpan", "Pengaturan .env berhasil diperbarui! Restart bot agar perubahan berlaku.")

    def on_closing(self):
        if self.process:
            if messagebox.askokcancel("Keluar", "Bot masih berjalan. Matikan bot dan tutup panel kontrol?"):
                self.stop_bot()
                self.root.destroy()
        else:
            self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = AdminPanelBPS(root)
    root.mainloop()
