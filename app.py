from pathlib import Path
import os
import sys
import subprocess
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinterdnd2 import COPY, DND_FILES, REFUSE_DROP, TkinterDnD
from engine import prepare


class App(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title('OGA | preparador_DATAREQ')
        self.geometry('760x375')
        self.minsize(620, 355)
        self.configure(bg='#f3f6fb')
        self.busy = False
        self.events = queue.Queue()
        self.path = tk.StringVar()
        self.status = tk.StringVar(value='Selecciona o arrastra el archivo Excel a la ventana.')
        self.option_add('*Font', ('Segoe UI', 10))
        box = tk.Frame(self, bg='white', padx=20, pady=18)
        box.pack(fill='both', expand=True, padx=24, pady=22)
        header = tk.Frame(box, bg='white')
        header.pack(fill='x')
        self.logo = tk.PhotoImage(file=str(Path(__file__).resolve().parent / 'assets' / 'logo.png'))
        self.iconphoto(True, self.logo)
        tk.Label(header, image=self.logo, bg='white').pack(side='left', padx=(0, 12))
        ttk.Button(header, text='Manual de usuario', command=self.open_manual).pack(side='right')
        titles = tk.Frame(header, bg='white')
        titles.pack(side='left')
        tk.Label(titles, text='OGA  /  COMPRAS', bg='white', fg='#1769ed').pack(anchor='w')
        tk.Label(titles, text='Preparador DATAREQ', bg='white', fg='#172b4d',
                 font=('Segoe UI', 21, 'bold')).pack(anchor='w')
        row = ttk.Frame(box)
        row.pack(fill='x', pady=14)
        ttk.Entry(row, textvariable=self.path, state='readonly').pack(side='left', fill='x', expand=True)
        self.pick = ttk.Button(row, text='Seleccionar archivo', command=self.browse)
        self.pick.pack(side='left', padx=(8,0))
        actions = tk.Frame(box, bg="white")
        actions.pack(fill="x")
        self.run = tk.Button(actions, text='Preparar y guardar', bg='#1769ed', fg='white',
                             command=self.save, state='disabled')
        self.run.pack(side='left')
        self.result = None
        self.results_btn = ttk.Button(actions, text='Ver resultados', command=self.show_result, state='disabled')
        self.results_btn.pack(side='left', padx=10)
        self.loading = tk.Canvas(box, height=32, bg='white', highlightthickness=0)
        self.loading.pack(fill='x', pady=(8, 0))
        self.loading_logo = self.logo.subsample(2)
        self.ball = self.loading.create_image(0, 16, anchor='w', image=self.loading_logo, state='hidden')
        self.animation = None
        tk.Label(box, textvariable=self.status, bg='white', fg='#62748e', wraplength=510).pack(anchor='w', pady=10)
        self.register_widgets(self)
        self.protocol('WM_DELETE_WINDOW', lambda: None if self.busy else self.destroy())

    def animate_logo(self):
        limit = max(0, self.loading.winfo_width() - self.loading_logo.width())
        x = self.loading.coords(self.ball)[0] + self.step
        if x >= limit or x <= 0:
            self.step = -abs(self.step) if x >= limit else abs(self.step)
        self.loading.coords(self.ball, min(limit, max(0, x)), 16)
        self.animation = self.after(20, self.animate_logo)

    def open_manual(self):
        base = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
        pdf = base / 'manual' / 'manual.pdf'
        if not pdf.is_file():
            messagebox.showinfo('Manual de usuario', f'El manual estará disponible al colocar el PDF en:\n{pdf}', parent=self)
            return
        try:
            os.startfile(str(pdf))
        except OSError as exc:
            messagebox.showerror('Manual de usuario', str(exc), parent=self)

    def show_result(self):
        if self.result and self.result.is_file():
            try:
                subprocess.Popen(['explorer.exe', '/select,', str(self.result)])
            except OSError as exc:
                messagebox.showerror('Ver resultados', str(exc), parent=self)
        else:
            messagebox.showinfo('Ver resultados', 'El archivo ya no está en la ubicación donde se guardó.', parent=self)

    def register_widgets(self, widget):
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind('<<Drop>>', self.drop)
        for child in widget.winfo_children():
            self.register_widgets(child)

    def drop(self, event):
        if self.busy:
            return REFUSE_DROP
        paths = self.tk.splitlist(event.data)
        if len(paths) == 1 and self.select(paths[0]):
            return COPY
        if len(paths) != 1:
            messagebox.showinfo('DATAREQ', 'Arrastra un archivo a la vez.')
        return REFUSE_DROP

    def select(self, path):
        p = Path(path)
        if p.suffix.lower() not in {'.xls','.xlsx'} or not p.is_file():
            messagebox.showerror('DATAREQ', 'Selecciona un archivo .xls o .xlsx disponible.')
            return False
        self.path.set(str(p))
        self.status.set('Se eliminarán las filas con nom vacío o numero igual a cero y se completarán los códigos.')
        self.run.configure(state='normal')
        return True

    def browse(self):
        path = filedialog.askopenfilename(filetypes=[('Excel','*.xls *.xlsx')])
        if path:
            self.select(path)

    def save(self):
        p = Path(self.path.get())
        dest = filedialog.asksaveasfilename(initialdir=str(p.parent), initialfile=p.stem+'_PREPARADO'+p.suffix,
            defaultextension=p.suffix, filetypes=[('Excel','*'+p.suffix)], confirmoverwrite=True)
        if not dest:
            return
        self.pending_result = Path(dest).resolve()
        self.results_btn.configure(state="disabled")
        self.step = 5
        self.loading.coords(self.ball, 0, 16)
        self.loading.itemconfigure(self.ball, state='normal')
        self.animate_logo()
        self.busy = True
        self.pick.configure(state='disabled')
        self.run.configure(state='disabled')
        self.status.set('Preparando DATAREQ…')
        def worker():
            try:
                blanks, zeros, notes, filled = prepare(p, dest)
                self.events.put((True, f'Filas eliminadas por nom vacío: {blanks}. Por numero igual a cero: {zeros}. {notes} celdas NOTA limpiadas y marcadas en amarillo en B. Celdas rellenadas y guardadas como valores: {filled}. Guardado en {dest}'))
            except Exception as exc:
                self.events.put((False, str(exc)))
        threading.Thread(target=worker, daemon=True).start()
        self.after(100, self.poll)

    def poll(self):
        try:
            ok, msg = self.events.get_nowait()
        except queue.Empty:
            self.after(100, self.poll)
            return
        self.busy = False
        self.run.configure(state='normal')
        self.pick.configure(state='normal')
        self.after_cancel(self.animation)
        self.animation = None
        self.loading.itemconfigure(self.ball, state='hidden')
        if ok:
            self.result = self.pending_result
        self.results_btn.configure(state="normal" if self.result else "disabled")
        self.status.set(msg)
        if ok:
            messagebox.showinfo('Modificación completada', msg, parent=self)
        else:
            messagebox.showerror('Preparador DATAREQ', msg)


if __name__ == '__main__':
    App().mainloop()
