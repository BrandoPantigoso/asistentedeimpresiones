# -*- coding: utf-8 -*-
import tkinterdnd2 as dnd
import ttkbootstrap as ttk
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk
import fitz
import os
import tempfile
import io
import threading

try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False

try:
    import win32print, win32ui, win32con, win32gui, win32com.client
    from PIL import ImageWin
    PRINTERS_AVAILABLE = [printer[2] for printer in win32print.EnumPrinters(2)]
    WORD_AVAILABLE = True
except ImportError:
    PRINTERS_AVAILABLE = ["No se pudo cargar la lista"]
    WORD_AVAILABLE = False

# --- URLs DE LOS ICONOS ---
URL_ICON_WINDOW = "https://img.icons8.com/ios-filled/50/FFFFFF/print.png"
URL_ICON_PDF = "https://img.icons8.com/color/48/pdf.png"
URL_ICON_DOCX = "https://img.icons8.com/color/48/microsoft-word-2019.png"
URL_ICON_FILE = "https://img.icons8.com/color/48/file.png"
URL_ICON_ADD = "https://img.icons8.com/material-outlined/48/00bc8c/add.png"
URL_ICON_REMOVE = "https://img.icons8.com/material-outlined/48/ffc107/trash.png"
URL_ICON_CLEAR = "https://img.icons8.com/material-outlined/48/dc3545/delete-sign.png"
URL_ICON_PRINT = "https://img.icons8.com/material-rounded/48/ffffff/print.png"


class PrintApp(dnd.Tk):
    def __init__(self):
        super().__init__()
        
        self.style = ttk.Style(theme="darkly")
        self.title("Asistente de Impresión")
        
        window_width = 900
        window_height = 620
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        center_x = int(screen_width/2 - window_width / 2)
        center_y = int(screen_height/2.3 - window_height / 2)
        self.geometry(f'{window_width}x{window_height}+{center_x}+{center_y}')
        
        self.resizable(False, False)
        
        self.file_list = []
        self.printers = PRINTERS_AVAILABLE
        self.current_preview_doc = None
        self.current_page_num = 0
        self.total_pages = 0
        self.temp_preview_pdf_path = None

        if not self._load_icons():
            self.destroy(); return

        self._create_menu()
        self._create_widgets()

    def _create_menu(self):
        menubar = tk.Menu(self)
        self.config(menu=menubar)
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Ayuda", menu=help_menu)
        help_menu.add_command(label="Instrucciones", command=self._show_instructions)
        help_menu.add_separator()
        help_menu.add_command(label="Acerca de...", command=self._show_about)

    def _show_instructions(self):
        instructions = (
            "Bienvenido al Asistente de Impresión.\n\n"
            "1. Añade archivos PDF o Word arrastrándolos a la lista o usando el botón '+'.\n\n"
            "2. Selecciona un archivo de la lista para previsualizarlo a la derecha.\n\n"
            "3. Usa los botones '<' y '>' para navegar por las páginas del documento.\n\n"
            "4. Elige una impresora del menú desplegable.\n\n"
            "5. Haz clic en 'Imprimir Todo' para enviar todos los archivos de la lista a la impresora seleccionada."
        )
        messagebox.showinfo("Instrucciones", instructions)

    def _show_about(self):
        about_text = (
            "Asistente de Impresión v1.5\n\n"
            "Una herramienta simple para imprimir múltiples documentos en lote.\n\n"
            "Desarrollado por Panti para la comunidad."
        )
        messagebox.showinfo("Acerca de", about_text)

    def _create_widgets(self):
        self.columnconfigure(0, weight=2, uniform='group1')
        self.columnconfigure(1, weight=5, uniform='group1')
        self.rowconfigure(0, weight=1)

        left_frame = ttk.Frame(self, padding=(20, 10))
        left_frame.grid(row=0, column=0, sticky="nsew")
        left_frame.rowconfigure(1, weight=1)

        list_container = ttk.Frame(left_frame, bootstyle="secondary", padding=1)
        list_container.pack(fill="both", expand=True, pady=(10, 0))
        list_container.rowconfigure(0, weight=1)
        list_container.columnconfigure(0, weight=1)

        self.drop_target_label = ttk.Label(list_container, text="Arrastra aquí o usa el botón '+'", anchor="center", font=("-size 10 -slant italic"))
        
        self.tree = ttk.Treeview(list_container, show="tree", columns=("filepath",), displaycolumns=())
        
        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        
        self.tree.drop_target_register(dnd.DND_FILES)
        self.tree.dnd_bind('<<Drop>>', self.on_drop)
        self.tree.bind("<<TreeviewSelect>>", self.on_file_select)
        
        self.style.configure("Treeview", rowheight=35, font=("-size 10"))
        self.style.map("Treeview", background=[('selected', self.style.colors.primary)])
        
        controls_frame = ttk.Frame(left_frame)
        controls_frame.pack(pady=15)
        
        ttk.Button(controls_frame, image=self.icon_add, command=self.add_files, bootstyle="outline-success").pack(side="left", padx=4, ipady=2)
        ttk.Button(controls_frame, image=self.icon_remove, command=self.remove_file, bootstyle="outline-warning").pack(side="left", padx=4, ipady=2)
        ttk.Button(controls_frame, image=self.icon_clear, command=self.clear_files, bootstyle="outline-danger").pack(side="left", padx=4, ipady=2)
        
        ttk.Label(left_frame, text="Impresora:", font=("-size 12 -weight bold")).pack(fill="x", pady=(15, 5))
        self.printer_combo = ttk.Combobox(left_frame, values=self.printers, state="readonly")
        self.printer_combo.pack(fill="x", ipady=4)
        if self.printers: self.printer_combo.current(0)
        
        self.print_button = ttk.Button(left_frame, text=" Imprimir Todo", image=self.icon_print, compound="left", command=self.start_printing_process, bootstyle="success")
        self.print_button.pack(side="bottom", pady=(20,10), ipady=8, fill="x")

        status_frame = ttk.Frame(left_frame)
        status_frame.pack(side="bottom", fill="x", pady=5)
        self.status_label = ttk.Label(status_frame, text="Listo")
        self.status_label.pack(fill="x")
        self.progress_bar = ttk.Progressbar(status_frame, mode='determinate', bootstyle="success-striped")
        self.progress_bar.pack(fill='x', pady=5)

        right_frame = ttk.Frame(self, padding=(0, 10, 20, 10))
        right_frame.grid(row=0, column=1, sticky="nsew")
        right_frame.rowconfigure(1, weight=1)
        right_frame.columnconfigure(0, weight=1)
        
        ttk.Label(right_frame, text="Vista Previa:", font=("-size 12 -weight bold")).grid(row=0, column=0, sticky="w", pady=(10, 5))

        preview_border = ttk.Frame(right_frame, bootstyle="secondary", padding=1)
        preview_border.grid(row=1, column=0, sticky="nsew")
        self.pdf_preview_label = ttk.Label(preview_border, text="Seleccione un archivo de la lista para visualizar", anchor="center")
        self.pdf_preview_label.pack(fill="both", expand=True)
        
        self.pagination_frame = ttk.Frame(right_frame)
        self.pagination_frame.grid(row=2, column=0, pady=15)
        self.prev_button = ttk.Button(self.pagination_frame, text="<", command=self.prev_page, bootstyle="outline-secondary")
        self.prev_button.pack(side="left")
        self.page_label = ttk.Label(self.pagination_frame, text="- / -", font=("-size 10"))
        self.page_label.pack(side="left", padx=15)
        self.next_button = ttk.Button(self.pagination_frame, text=">", command=self.next_page, bootstyle="outline-secondary")
        self.next_button.pack(side="left")
        
        self.update_pagination_controls()
        self.protocol("WM_DELETE_WINDOW", self._on_closing)
        self._toggle_drop_target_label()

    def _toggle_drop_target_label(self):
        if not self.file_list:
            self.tree.grid_remove()
            self.drop_target_label.grid(row=0, column=0, sticky="nsew")
        else:
            self.drop_target_label.grid_remove()
            self.tree.grid(row=0, column=0, sticky="nsew")

    def _load_icons(self):
        try:
            self.window_icon = self._create_icon_from_url(URL_ICON_WINDOW, size=(32, 32))
            self.iconphoto(True, self.window_icon)
            self.icon_add = self._create_icon_from_url(URL_ICON_ADD, size=(20, 20))
            self.icon_remove = self._create_icon_from_url(URL_ICON_REMOVE, size=(20, 20))
            self.icon_clear = self._create_icon_from_url(URL_ICON_CLEAR, size=(20, 20))
            self.icon_print = self._create_icon_from_url(URL_ICON_PRINT, size=(20, 20))
            self.file_icons = {
                '.pdf': self._create_icon_from_url(URL_ICON_PDF),
                '.docx': self._create_icon_from_url(URL_ICON_DOCX),
                'default': self._create_icon_from_url(URL_ICON_FILE)
            }
            return True
        except Exception as e:
            messagebox.showerror("Error de Conexión", f"No se pudieron descargar los iconos.\nVerifica tu conexión.\n\nError: {e}")
            return False

    def _create_icon_from_url(self, url, size=(24, 24)):
        response = requests.get(url, stream=True); response.raise_for_status()
        pil_image = Image.open(io.BytesIO(response.content)).resize(size, Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(pil_image)

    def _update_treeview(self):
        self.tree.delete(*self.tree.get_children())
        for f in self.file_list:
            ext = os.path.splitext(f)[1].lower()
            icon = self.file_icons.get(ext, self.file_icons['default'])
            self.tree.insert('', 'end', text=f"  {os.path.basename(f)}", values=(f,), image=icon)
        self._toggle_drop_target_label()

    def _cleanup_temp_preview(self):
        if self.temp_preview_pdf_path and os.path.exists(self.temp_preview_pdf_path):
            try: os.unlink(self.temp_preview_pdf_path)
            except Exception as e: print(f"Error al borrar archivo temporal: {e}")
        self.temp_preview_pdf_path = None

    def _on_closing(self):
        self._cleanup_temp_preview()
        if self.current_preview_doc: self.current_preview_doc.close()
        self.destroy()

    def _convert_docx_to_pdf(self, docx_path, result_container):
        try:
            temp_pdf_path = None; word = None; doc = None
            word = win32com.client.Dispatch("Word.Application"); word.Visible = False
            doc = word.Documents.Open(os.path.abspath(docx_path))
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as temp: temp_pdf_path = temp.name
            doc.SaveAs(os.path.abspath(temp_pdf_path), FileFormat=17)
            result_container['path'] = temp_pdf_path
        except Exception as e:
            result_container['error'] = e
        finally:
            if doc: doc.Close(False)
            if word: word.Quit()

    def start_printing_process(self):
        if not self.file_list: return
        printer_name = self.printer_combo.get()
        if not printer_name or "No se pudo" in printer_name: return
        try:
            h_printer = win32print.OpenPrinter(printer_name)
            properties = win32print.GetPrinter(h_printer, 2); devmode = properties["pDevMode"]
            return_code = win32print.DocumentProperties(self.winfo_id(), h_printer, printer_name, devmode, devmode, win32con.DM_IN_PROMPT | win32con.DM_OUT_BUFFER)
            if return_code != win32con.IDOK:
                win32print.ClosePrinter(h_printer); return
        except Exception as e:
            messagebox.showerror("Error de Configuración", f"No se pudo abrir la configuración.\nError: {e}"); return
        finally:
            if 'h_printer' in locals(): win32print.ClosePrinter(h_printer)
        
        self.print_button.config(state="disabled"); self.status_label.config(text="Iniciando impresión...")
        self.progress_bar.start(); self.update_idletasks()
        try:
            for i, file_path in enumerate(self.file_list):
                ext = os.path.splitext(file_path)[1].lower()
                self.status_label.config(text=f"({i+1}/{len(self.file_list)}) Imprimiendo: {os.path.basename(file_path)}")
                self.update_idletasks()
                
                pdf_to_print = file_path; temp_pdf = None
                if ext == '.docx':
                    self.status_label.config(text=f"({i+1}/{len(self.file_list)}) Convirtiendo: {os.path.basename(file_path)}")
                    self.update_idletasks()
                    result_container = {}
                    self._convert_docx_to_pdf(file_path, result_container)
                    if result_container.get('error'): raise result_container['error']
                    temp_pdf = result_container.get('path')
                    if not temp_pdf: raise Exception("La conversión a PDF falló.")
                    pdf_to_print = temp_pdf

                self._print_pdf_raw(printer_name, pdf_to_print, devmode)
                
                if temp_pdf: os.unlink(temp_pdf)

                self.progress_bar['value'] = (i + 1) * (100 / len(self.file_list))

            self.status_label.config(text="¡Proceso completado!")
            messagebox.showinfo("Finalizado", "Todos los archivos han sido enviados a la cola de impresión.")
        except Exception as e:
            self.status_label.config(text="Error de impresión.")
            messagebox.showerror("Error Inesperado", f"Ocurrió un error grave durante la impresión:\n{e}")
        finally:
            self.print_button.config(state="normal"); self.progress_bar.stop(); self.progress_bar['value'] = 0
            
    def _print_pdf_raw(self, printer_name, file_path, devmode):
        try:
            h_dc = win32gui.CreateDC("WINSPOOL", printer_name, devmode); hdc = win32ui.CreateDCFromHandle(h_dc)
            doc = fitz.open(file_path); hdc.StartDoc(file_path)
            for page_num in range(len(doc)):
                hdc.StartPage()
                page = doc.load_page(page_num); pix = page.get_pixmap(dpi=300)
                pil_image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                dib = ImageWin.Dib(pil_image)
                pw = hdc.GetDeviceCaps(win32con.HORZRES); ph = hdc.GetDeviceCaps(win32con.VERTRES)
                iw, ih = pil_image.size
                scale = min(pw / iw, ph / ih)
                nw, nh = int(iw * scale), int(ih * scale)
                x, y = (pw - nw) // 2, (ph - nh) // 2
                dib.draw(hdc.GetHandleOutput(), (x, y, x + nw, y + nh))
                hdc.EndPage()
            hdc.EndDoc(); doc.close()
        finally:
            if 'hdc' in locals(): hdc.DeleteDC()
            
    def add_files(self, *args):
        files = filedialog.askopenfilenames(filetypes=[("Documentos Soportados", "*.pdf *.docx"), ("Todos los archivos", "*.*")])
        if files:
            for f in files:
                if f not in self.file_list: self.file_list.append(f)
            self._update_treeview()
    
    def on_drop(self, event):
        files = [f for f in self.tk.splitlist(event.data) if f.lower().endswith(('.pdf', '.docx'))]
        if files:
            for f in files:
                if f not in self.file_list: self.file_list.append(f)
            self._update_treeview()

    def remove_file(self):
        selected_items = self.tree.selection()
        if not selected_items: return
        files_to_remove = [self.tree.item(item, 'values')[0] for item in selected_items]
        self.file_list = [f for f in self.file_list if f not in files_to_remove]
        self._update_treeview()
        if not self.file_list: self.show_preview_error("Seleccione un archivo de la lista para visualizar")
    
    def clear_files(self):
        self.file_list.clear()
        self._update_treeview()
        self.show_preview_error("Seleccione un archivo de la lista para visualizar")

    def on_file_select(self, event):
        selected_items = self.tree.selection()
        if not selected_items: return
        self._cleanup_temp_preview() 
        file_path = self.tree.item(selected_items[0], 'values')[0]
        ext = os.path.splitext(file_path)[1].lower()
        if ext == '.pdf': self._update_pdf_preview(file_path)
        elif WORD_AVAILABLE and ext == '.docx': self._update_word_as_pdf_preview(file_path)
    
    def _update_word_as_pdf_preview(self, file_path):
        loading_window = self._create_loading_window()
        result_container = {}
        conversion_thread = threading.Thread(target=self._convert_docx_to_pdf, args=(file_path, result_container))
        conversion_thread.start()
        self.after(100, self._check_conversion_status, conversion_thread, result_container, loading_window)

    def _create_loading_window(self):
        loading_win = tk.Toplevel(self)
        loading_win.overrideredirect(True)
        loading_win.grab_set()
        x = self.winfo_x() + (self.winfo_width() // 2) - 150
        y = self.winfo_y() + (self.winfo_height() // 2) - 50
        loading_win.geometry(f"300x100+{x}+{y}")
        frame = ttk.Frame(loading_win, bootstyle="secondary", padding=20)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Convirtiendo documento...", font=("-size 10")).pack(pady=5)
        pb = ttk.Progressbar(frame, mode='indeterminate', bootstyle="success")
        pb.pack(pady=10, fill="x", expand=True)
        pb.start()
        return loading_win

    def _check_conversion_status(self, thread, result, window):
        if thread.is_alive():
            self.after(100, self._check_conversion_status, thread, result, window)
        else:
            window.destroy()
            if result.get('error'):
                self.show_preview_error(f"Error al previsualizar Word:\n{result['error']}"); self.status_label.config(text="Error")
            else:
                self.temp_preview_pdf_path = result.get('path')
                if self.temp_preview_pdf_path:
                    self._update_pdf_preview(self.temp_preview_pdf_path)
                    self.status_label.config(text="Listo")
                else:
                    self.show_preview_error("Error: La conversión de Word no devolvió un archivo.")

    def _update_pdf_preview(self, file_path):
        if self.current_preview_doc: self.current_preview_doc.close()
        try:
            self.current_preview_doc = fitz.open(file_path)
            self.total_pages = len(self.current_preview_doc)
            self.current_page_num = 0
            self.render_page()
        except Exception as e: 
            self.show_preview_error(f"Error al abrir PDF:\n{e}")
        self.update_pagination_controls()

    def render_page(self):
        try:
            cw, ch = self.pdf_preview_label.winfo_width(), self.pdf_preview_label.winfo_height()
            if cw < 50: self.after(50, self.render_page); return
            page = self.current_preview_doc.load_page(self.current_page_num)
            pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
            image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            image.thumbnail((cw, ch), Image.Resampling.LANCZOS)
            photo_image = ImageTk.PhotoImage(image)
            self.pdf_preview_label.config(image=photo_image, text="")
            self.pdf_preview_label.image = photo_image
        except Exception as e: 
            self.show_preview_error(f"Error al renderizar:\n{e}")
        self.update_pagination_controls()

    def change_page(self, direction):
        if self.current_preview_doc and 0 <= self.current_page_num + direction < self.total_pages:
            self.current_page_num += direction
            self.render_page()

    def prev_page(self): self.change_page(-1)
    def next_page(self): self.change_page(1)

    def show_preview_error(self, message):
        self.pdf_preview_label.config(image='', text=message)
        self.pdf_preview_label.image = None
        if self.current_preview_doc: 
            self.current_preview_doc.close(); self.current_preview_doc = None
        self._cleanup_temp_preview()
        self.total_pages = 0
        self.update_pagination_controls()
    
    def update_pagination_controls(self):
        if self.total_pages > 0:
            self.page_label.config(text=f"{self.current_page_num + 1} / {self.total_pages}")
            self.prev_button.config(state="normal" if self.current_page_num > 0 else "disabled")
            self.next_button.config(state="normal" if self.current_page_num < self.total_pages - 1 else "disabled")
        else:
            self.page_label.config(text="- / -")
            self.prev_button.config(state="disabled")
            self.next_button.config(state="disabled")

if __name__ == "__main__":
    if not REQUESTS_AVAILABLE:
        messagebox.showerror("Falta Librería: requests", "La librería 'requests' es necesaria.\n\nInstálala con: py -m pip install requests")
        exit()

    app = PrintApp()
    
    if WORD_AVAILABLE:
        app.mainloop()
    else:
        if not WORD_AVAILABLE: messagebox.showwarning("Falta Dependencia", "El soporte para archivos de Word está deshabilitado.")
        if app.winfo_exists():
            app.mainloop()