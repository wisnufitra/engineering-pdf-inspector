import os
import sys
import threading
from typing import List, Dict, Any, Optional

# --- Third Party Imports ---
import fitz  # PyMuPDF
import customtkinter as ctk
import pandas as pd
from PIL import Image
from tkinter import filedialog, messagebox

# --- Excel & Word Imports ---
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.shared import Pt, Cm
from collections import Counter

# --- KONFIGURASI CONSTANTS ---
class Config:
    COLOR_PRIMARY = "#004F9F"
    COLOR_SECONDARY = "#E3F2FD"
    COLOR_BG_MAIN = "#F4F6F9"
    COLOR_DANGER = "#C62828"
    FONT_MAIN = "Segoe UI"
    FONT_MONO = "Consolas"
    APP_TITLE = "PT Yokogawa Indonesia - Engineering Document Inspector"
    APP_SIZE = "1280x850"
    MIN_SIZE = (1100, 700)

# Setup CustomTkinter Global Settings
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("dark-blue")


class YokogawaPDFInspector(ctk.CTk):
    def __init__(self):
        super().__init__()

        # --- Window Setup ---
        self.title(Config.APP_TITLE)
        self.geometry(Config.APP_SIZE)
        self.minsize(*Config.MIN_SIZE)
        
        # Grid Configuration
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- State Variables ---
        self.current_data: List[Dict[str, Any]] = []
        self.filtered_data: List[Dict[str, Any]] = []
        self.current_filename: str = ""
        self.search_var = ctk.StringVar()

        # --- Initialize UI ---
        self.setup_sidebar()
        self.setup_main_area()

    # =========================================================================
    # 1. SIDEBAR SETUP
    # =========================================================================
    def setup_sidebar(self):
        """Membangun panel sidebar kiri"""
        self.sidebar = ctk.CTkFrame(self, width=280, corner_radius=0, fg_color=Config.COLOR_PRIMARY)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_rowconfigure(12, weight=1)

        # Logo Area
        self.logo_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.logo_frame.grid(row=0, column=0, padx=20, pady=(30, 10), sticky="ew")
        self.load_logo()

        ctk.CTkLabel(
            self.sidebar, 
            text="Engineering Dept.",
            font=(Config.FONT_MAIN, 12, "bold"), 
            text_color="#AECFEB"
        ).grid(row=1, column=0, padx=20, pady=(0, 20))

        # Input Controls
        self.btn_upload = self._create_sidebar_btn("📂 Deep Scan PDF", self.start_pdf_process_thread, row=2)
        
        # Reset Button
        self.btn_reset = self._create_sidebar_btn(
            "🗑 Reset / Clear Data", 
            self.reset_application, 
            row=3, 
            bg_color=Config.COLOR_DANGER, 
            text_color="white"
        )

        # Progress Bar
        self.progress_bar = ctk.CTkProgressBar(
            self.sidebar, mode="determinate", height=8, progress_color="#4CAF50", fg_color="#003666"
        )
        self.progress_bar.set(0)
        self.progress_bar.grid(row=4, column=0, padx=20, pady=15, sticky="ew")
        self.progress_bar.grid_remove()

        # Tools Header
        ctk.CTkLabel(
            self.sidebar, 
            text="TOOLS & EXPORT", 
            text_color="#4da3d4", 
            font=(Config.FONT_MAIN, 10, "bold"), 
            anchor="w"
        ).grid(row=5, column=0, padx=25, pady=(20, 5), sticky="w")

        # Export Buttons
        self.btn_excel = self._create_sidebar_btn("💾 Export to Excel", self.export_excel, row=6, bg_color="#217346", state="disabled")
        self.btn_word = self._create_sidebar_btn("📝 Export to Word", self.export_word, row=7, bg_color="#2B579A", state="disabled")

        # Footer
        ctk.CTkLabel(
            self.sidebar, 
            text="Developed by:\nWisnu Fitra Rachman",
            text_color="#AECFEB", 
            font=(Config.FONT_MAIN, 10)
        ).grid(row=13, column=0, padx=20, pady=20)

    def _create_sidebar_btn(self, text, command, row, bg_color="white", text_color=None, state="normal"):
        """Helper untuk membuat tombol sidebar yang konsisten"""
        if text_color is None:
            text_color = Config.COLOR_PRIMARY if bg_color == "white" else "white"
            
        btn = ctk.CTkButton(
            self.sidebar, text=text, command=command, height=45,
            fg_color=bg_color, text_color=text_color,
            font=(Config.FONT_MAIN, 13, "bold"), 
            hover_color="#E0E0E0" if bg_color == "white" else None,
            anchor="w", state=state
        )
        btn.grid(row=row, column=0, padx=20, pady=6, sticky="ew")
        return btn

    # =========================================================================
    # 2. MAIN AREA SETUP
    # =========================================================================
    def setup_main_area(self):
        """Membangun area utama dashboard"""
        self.main_frame = ctk.CTkFrame(self, fg_color=Config.COLOR_BG_MAIN)
        self.main_frame.grid(row=0, column=1, sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(3, weight=1)

        # --- Header Bar ---
        self.top_bar = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.top_bar.grid(row=0, column=0, sticky="ew", padx=30, pady=(30, 10))

        header_left = ctk.CTkFrame(self.top_bar, fg_color="transparent")
        header_left.pack(side="left")

        ctk.CTkLabel(
            header_left, text="Inspection Dashboard", 
            font=(Config.FONT_MAIN, 24, "bold"), text_color="#333"
        ).pack(anchor="w")

        self.lbl_filename = ctk.CTkLabel(
            header_left, text="No Document Loaded", 
            font=(Config.FONT_MAIN, 14), text_color="gray"
        )
        self.lbl_filename.pack(anchor="w")

        # Search Box
        self.search_var.trace("w", self.filter_data)
        self.entry_search = ctk.CTkEntry(
            self.top_bar, placeholder_text="🔍 Search comments...", 
            width=300, textvariable=self.search_var
        )
        self.entry_search.pack(side="right", anchor="n")

        # --- Stats Area ---
        self.stats_container = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.stats_container.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 20))
        self.stats_container.grid_columnconfigure((0, 1, 2), weight=1)

        self.stat_total = self._create_stat_card(0, "Total Findings", "0")
        self.stat_user = self._create_stat_card(1, "Top Reviewer", "-")
        self.stat_page = self._create_stat_card(2, "Busiest Page", "-")

        # --- List Area ---
        self.lbl_list_title = ctk.CTkLabel(
            self.main_frame, text="Detailed Comment Log", 
            font=(Config.FONT_MAIN, 16, "bold"), text_color="#555", anchor="w"
        )
        self.lbl_list_title.grid(row=2, column=0, padx=30, pady=(0, 5), sticky="w")

        self.scroll_view = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent", label_text="")
        self.scroll_view.grid(row=3, column=0, sticky="nsew", padx=20, pady=(0, 20))

        self.show_empty_state_message()

    def _create_stat_card(self, col, title, value):
        card = ctk.CTkFrame(self.stats_container, fg_color="white", corner_radius=10, height=100)
        card.grid(row=0, column=col, padx=10, sticky="ew")
        card.pack_propagate(False)

        ctk.CTkLabel(card, text=title, font=(Config.FONT_MAIN, 12), text_color="gray").pack(pady=(15, 0))
        lbl_value = ctk.CTkLabel(card, text=value, font=(Config.FONT_MAIN, 28, "bold"), text_color=Config.COLOR_PRIMARY)
        lbl_value.pack()
        return lbl_value

    def show_empty_state_message(self):
        for widget in self.scroll_view.winfo_children():
            widget.destroy()
        
        msg_frame = ctk.CTkFrame(self.scroll_view, fg_color="transparent")
        msg_frame.pack(pady=50)
        
        ctk.CTkLabel(msg_frame, text="Ready to Scan", font=(Config.FONT_MAIN, 20, "bold"), text_color="gray").pack()
        ctk.CTkLabel(msg_frame, text="Please upload a PDF file to begin analysis.", font=(Config.FONT_MAIN, 12), text_color="gray").pack()

    # =========================================================================
    # 3. CORE LOGIC
    # =========================================================================
    def reset_application(self):
        if self.current_data:
            confirm = messagebox.askyesno("Konfirmasi Reset", "Yakin ingin mereset aplikasi?")
            if not confirm: return

        self.current_data = []
        self.filtered_data = []
        self.current_filename = ""
        self.search_var.set("")

        self.show_empty_state_message()
        self.stat_total.configure(text="0")
        self.stat_user.configure(text="-")
        self.stat_page.configure(text="-")
        self.lbl_filename.configure(text="No Document Loaded", text_color="gray")
        
        self.btn_excel.configure(state="disabled")
        self.btn_word.configure(state="disabled")
        self.progress_bar.grid_remove()
        self.btn_upload.configure(state="normal")

    def start_pdf_process_thread(self):
        if self.current_data:
            self.reset_application()
            if self.current_data: return

        threading.Thread(target=self.process_pdf, daemon=True).start()

    def process_pdf(self):
        file_path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if not file_path: return

        filename = os.path.basename(file_path)
        self.current_filename = filename

        # Reset UI State
        self.current_data = []
        self.filtered_data = []
        self.search_var.set("")
        self.progress_bar.grid()
        self.progress_bar.set(0)
        self.btn_upload.configure(state="disabled")
        self.btn_reset.configure(state="disabled")
        self.stat_total.configure(text="0")
        self.lbl_filename.configure(text=f"📄 Active File: {filename}", text_color=Config.COLOR_PRIMARY)

        try:
            doc = fitz.open(file_path)
            total_pages = len(doc)
            temp_data = []
            all_users = []
            all_pages = []

            for i, page in enumerate(doc):
                self.progress_bar.set((i + 1) / total_pages)
                
                annots = page.annots()
                if not annots: continue
                
                annot_list = list(annots)
                # Sort by vertical position (y), then horizontal (x)
                annot_list.sort(key=lambda x: (round(x.rect.y0, 1), x.rect.x0))

                for annot in annot_list:
                    # Skip Type 1 (usually just highlights without text, depending on reader)
                    if annot.type[0] == 1: continue

                    info = annot.info
                    user = info.get("title", "Unknown")
                    subject = info.get("subject", "Note")
                    content = info.get("content", "").strip()

                    # Handle Popup annotations
                    if not content:
                        popup = annot.popup_xref
                        if popup:
                            try:
                                popup_annot = page.load_annot(popup)
                                if popup_annot: 
                                    content = popup_annot.info.get("content", "").strip()
                            except Exception:
                                pass

                    # Handle FreeText
                    if not content and annot.type[0] == 2:
                        content = annot.get_text().strip()

                    # Handle Graphics/Markup
                    if not content:
                        if annot.type[0] in [8, 9, 10, 11]:
                            content = f"[{subject} - No Text]"
                        else:
                            content = f"[{subject} / Graphic]"

                    item = {
                        "Page": i + 1,
                        "User": user,
                        "Content": content,
                        "Type": subject,
                        "Date": self._format_pdf_date(info.get("creationDate", ""))
                    }
                    temp_data.append(item)
                    all_users.append(user)
                    all_pages.append(i + 1)

            doc.close()

            # Update Data
            self.current_data = temp_data
            self.filtered_data = temp_data
            self.update_stats(all_users, all_pages)
            self.refresh_comment_list()

            # Re-enable UI
            self.btn_upload.configure(state="normal")
            self.btn_reset.configure(state="normal")
            self.btn_excel.configure(state="normal")
            self.btn_word.configure(state="normal")
            self.progress_bar.grid_remove()

            messagebox.showinfo("Selesai", f"Sukses! File '{filename}' diproses.\nDitemukan {len(temp_data)} komentar.")

        except Exception as e:
            self.progress_bar.grid_remove()
            self.btn_upload.configure(state="normal")
            self.btn_reset.configure(state="normal")
            self.lbl_filename.configure(text="Error Loading File", text_color=Config.COLOR_DANGER)
            messagebox.showerror("Error", f"Gagal memproses PDF:\n{str(e)}")

    def update_stats(self, all_users, all_pages):
        self.stat_total.configure(text=str(len(self.current_data)))

        if all_users:
            top_user = Counter(all_users).most_common(1)[0][0]
            display_user = top_user[:14] + ".." if len(top_user) > 14 else top_user
            self.stat_user.configure(text=display_user)
        else:
            self.stat_user.configure(text="-")

        if all_pages:
            top_page = Counter(all_pages).most_common(1)[0][0]
            self.stat_page.configure(text=f"Pg {top_page}")
        else:
            self.stat_page.configure(text="-")

    def filter_data(self, *args):
        search_term = self.search_var.get().lower()
        if not search_term:
            self.filtered_data = self.current_data
        else:
            self.filtered_data = [
                item for item in self.current_data
                if search_term in item['Content'].lower() or search_term in item['User'].lower()
            ]
        self.refresh_comment_list()

    def refresh_comment_list(self):
        for widget in self.scroll_view.winfo_children():
            widget.destroy()

        if not self.filtered_data:
            if not self.current_data:
                self.show_empty_state_message()
            else:
                ctk.CTkLabel(self.scroll_view, text="No matches found.", text_color="gray").pack(pady=20)
            return

        # Limit rendering for performance
        limit = 100
        for i, item in enumerate(self.filtered_data, start=1):
            if i > limit:
                ctk.CTkLabel(
                    self.scroll_view, 
                    text=f"... and {len(self.filtered_data)-limit} more items ...", 
                    text_color="gray"
                ).pack(pady=10)
                break
            self._create_comment_card(i, item)

    def _create_comment_card(self, index, data):
        card = ctk.CTkFrame(self.scroll_view, fg_color="white", corner_radius=8, border_width=1, border_color="#E0E0E0")
        card.pack(fill="x", padx=10, pady=5)
        card.grid_columnconfigure(1, weight=1)

        # Left Panel (Number & Page)
        left_panel = ctk.CTkFrame(card, fg_color=Config.COLOR_SECONDARY, corner_radius=6, width=50)
        left_panel.grid(row=0, column=0, rowspan=2, padx=10, pady=10, sticky="ns")

        ctk.CTkLabel(left_panel, text=f"#{index}", font=("Arial", 14, "bold"), text_color=Config.COLOR_PRIMARY).place(relx=0.5, rely=0.25, anchor="center")
        ctk.CTkFrame(left_panel, height=2, fg_color="#BBDEFB").place(relx=0.2, rely=0.45, relwidth=0.6)
        ctk.CTkLabel(left_panel, text="Pg", font=("Arial", 9), text_color="gray").place(relx=0.5, rely=0.6, anchor="center")
        ctk.CTkLabel(left_panel, text=str(data['Page']), font=("Arial", 16, "bold"), text_color="#333").place(relx=0.5, rely=0.8, anchor="center")

        # Header Info
        header = ctk.CTkFrame(card, fg_color="transparent", height=20)
        header.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(8, 0))

        ctk.CTkLabel(header, text=data['User'], font=(Config.FONT_MAIN, 12, "bold"), text_color="#333").pack(side="left")
        ctk.CTkLabel(header, text=f" • {data['Type']}", font=(Config.FONT_MAIN, 11), text_color="#0277BD").pack(side="left")
        ctk.CTkLabel(header, text=data['Date'], font=(Config.FONT_MAIN, 10), text_color="#999").pack(side="right")

        # Content Box
        text_len = len(data['Content'])
        box_height = 40 if text_len < 100 else (60 if text_len < 200 else 80)

        content_box = ctk.CTkTextbox(
            card, font=(Config.FONT_MONO, 11), text_color="#444",
            fg_color="#FAFAFA", height=box_height, corner_radius=4
        )
        content_box.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(5, 10))
        content_box.insert("0.0", data['Content'])
        content_box.configure(state="disabled")

    # =========================================================================
    # 4. EXPORT UTILS
    # =========================================================================
    def export_excel(self):
        if not self.current_data: return

        clean_name = os.path.splitext(self.current_filename)[0]
        default_name = f"Review_{clean_name}_{pd.Timestamp.now().strftime('%Y%m%d')}.xlsx"

        save_path = filedialog.asksaveasfilename(
            initialfile=default_name, 
            defaultextension=".xlsx", 
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path: return

        try:
            # Create DataFrame
            export_data = [{'No': i+1, **item} for i, item in enumerate(self.current_data)]
            df = pd.DataFrame(export_data)
            valid_cols = [c for c in ['No', 'Page', 'User', 'Type', 'Content', 'Date'] if c in df.columns]
            df = df[valid_cols]
            df.to_excel(save_path, index=False)

            # Styles
            wb = load_workbook(save_path)
            ws = wb.active
            ws.title = "Review Log"
            
            header_fill = PatternFill(start_color=Config.COLOR_PRIMARY[1:], end_color=Config.COLOR_PRIMARY[1:], fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

            # Widths
            ws.column_dimensions['A'].width = 6
            ws.column_dimensions['B'].width = 8
            ws.column_dimensions['C'].width = 20
            ws.column_dimensions['D'].width = 15
            ws.column_dimensions['E'].width = 60
            ws.column_dimensions['F'].width = 18

            for row in ws.iter_rows(min_row=1, max_row=len(export_data)+1):
                for cell in row:
                    cell.border = thin_border
                    cell.alignment = Alignment(vertical='top', wrap_text=True)
                    if cell.row == 1:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal='center', vertical='center')

            ws.auto_filter.ref = ws.dimensions
            wb.save(save_path)
            messagebox.showinfo("Export Berhasil", "Laporan Excel tersimpan.")

        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def export_word(self):
        if not self.current_data: return

        clean_name = os.path.splitext(self.current_filename)[0]
        default_name = f"Review_{clean_name}_{pd.Timestamp.now().strftime('%Y%m%d')}.docx"

        save_path = filedialog.asksaveasfilename(
            initialfile=default_name, 
            defaultextension=".docx", 
            filetypes=[("Word", "*.docx")]
        )
        if not save_path: return

        try:
            doc = Document()
            # Landscape Orientation
            section = doc.sections[0]
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width, section.page_height = section.page_height, section.page_width
            section.left_margin = Cm(1.5)
            section.right_margin = Cm(1.5)

            # Header
            p = section.header.paragraphs[0]
            p.text = "PT Yokogawa Indonesia - Engineering Document Review"
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

            # Title & Metadata
            h1 = doc.add_heading('PDF Comment Inspection Report', 0)
            h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            info_p = doc.add_paragraph()
            info_p.add_run(f'File Name\t: {self.current_filename}\n').bold = True
            info_p.add_run(f'Generated by\t: {os.getlogin()}\n')
            info_p.add_run(f'Date\t\t: {pd.Timestamp.now().strftime("%d %B %Y, %H:%M")}\n')
            info_p.add_run(f'Total Findings\t: {len(self.current_data)} comments')
            
            doc.add_paragraph() # Spacer

            # Table
            table = doc.add_table(rows=1, cols=6)
            table.style = 'Table Grid'
            headers = ['No', 'Page', 'User', 'Type', 'Comment Detail', 'Date']
            
            # Table Header
            hdr_cells = table.rows[0].cells
            for i, text in enumerate(headers):
                hdr_cells[i].text = text
                run = hdr_cells[i].paragraphs[0].runs[0]
                run.font.bold = True
                hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Table Rows
            for idx, item in enumerate(self.current_data):
                row_cells = table.add_row().cells
                row_cells[0].text = str(idx + 1)
                row_cells[1].text = str(item['Page'])
                row_cells[2].text = item['User']
                row_cells[3].text = item['Type']
                row_cells[4].text = item['Content']
                row_cells[5].text = item['Date']

                # Adjust Font Size
                for cell in row_cells:
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(9)

            doc.save(save_path)
            messagebox.showinfo("Export Berhasil", "Laporan Word tersimpan.")
            
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # =========================================================================
    # 5. UTILS
    # =========================================================================
    def _format_pdf_date(self, date_str: str) -> str:
        """Mengubah format tanggal PDF D:2023... menjadi Readable"""
        if date_str and len(date_str) >= 14:
            try:
                clean_str = date_str.replace("D:", "").replace("'", "")
                return f"{clean_str[6:8]}/{clean_str[4:6]}/{clean_str[0:4]} {clean_str[8:10]}:{clean_str[10:12]}"
            except Exception:
                return date_str
        return "-"

    def resource_path(self, relative_path: str) -> str:
        """Mendapatkan path resource untuk mode development maupun PyInstaller exe"""
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def load_logo(self):
        """Memuat logo perusahaan dengan scaling otomatis"""
        logo_filename = "logo_yokogawa.png"
        full_path = self.resource_path(logo_filename)

        if not os.path.exists(full_path):
            full_path = logo_filename

        try:
            if os.path.exists(full_path):
                pil_image = Image.open(full_path)
                w, h = pil_image.size
                
                # Logic resize proporsional
                target_w = 220
                ratio = target_w / w
                target_h = int(h * ratio)
                
                if target_h > 120:
                    target_h = 120
                    target_w = int(120 * (w / h))

                img = ctk.CTkImage(
                    light_image=pil_image, 
                    dark_image=pil_image, 
                    size=(target_w, target_h)
                )
                ctk.CTkLabel(self.logo_frame, text="", image=img).pack()
            else:
                self._show_text_logo()
        except Exception:
            self._show_text_logo()

    def _show_text_logo(self):
        """Fallback jika gambar logo gagal dimuat"""
        ctk.CTkLabel(
            self.logo_frame, 
            text="YOKOGAWA", 
            font=("Arial Black", 24), 
            text_color="white"
        ).pack()


if __name__ == "__main__":
    app = YokogawaPDFInspector()
    app.mainloop()