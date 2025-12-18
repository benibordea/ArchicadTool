import os
import sys
import tempfile
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
import xml.etree.ElementTree as ET
import subprocess

# optional modern themes with ttkbootstrap; fallback to standard ttk.Style
try:
    from ttkbootstrap import Style as TtkBootStyle
except Exception:
    TtkBootStyle = None

try:
    from docx import Document
except Exception as e:
    raise RuntimeError("python-docx is required: pip install python-docx") from e

def resource_path(path=""):
    """Return bundled resource path (works with PyInstaller _MEIPASS)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, path)

class ArchiCADDocTool:
    def __init__(self, root):
        self.root = root
        self.root.title("ArchiCAD Doc Tool by Beni")
        # Apply modern style if available
        if TtkBootStyle is not None:
            # ttkbootstrap style object
            self.style = TtkBootStyle(theme="flatly")
        else:
            self.style = ttk.Style(root)
            try:
                self.style.theme_use("clam")
            except Exception:
                pass
        # prefer a readable system font on Windows (use tkinter.font to avoid Tcl parsing issues)
        try:
            import tkinter.font as tkfont
            tkfont.nametofont("TkDefaultFont").configure(family="Segoe UI", size=9)
        except Exception:
            pass

        self.xml_file_path = tk.StringVar(value="")
        self.template_dir = resource_path("")
        self.template_folder_var = tk.StringVar(value=self.template_dir)
        self.status_var = tk.StringVar(value="Ready")

        main_frame = ttk.Frame(root, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Button(main_frame, text="Select XML File", command=self.select_xml).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Label(main_frame, textvariable=self.xml_file_path, relief="sunken", width=60, anchor="w").grid(row=0, column=1, padx=6, pady=6, sticky="ew")

        # Template folder controls
        ttk.Label(main_frame, text="Template folder:").grid(row=1, column=0, padx=6, pady=2, sticky="w")
        ttk.Label(main_frame, textvariable=self.template_folder_var, width=60, anchor="w").grid(row=1, column=1, padx=6, pady=2, sticky="ew")
        ttk.Button(main_frame, text="Change", command=self.select_template_folder, width=10).grid(row=1, column=2, padx=6, pady=2, sticky="e")
        ttk.Button(main_frame, text="Open Folder", command=self.open_template_folder, width=12).grid(row=1, column=3, padx=6, pady=2, sticky="e")
        ttk.Button(main_frame, text="Preview", command=self.preview_template, width=10).grid(row=1, column=4, padx=6, pady=2, sticky="e")

        # CERERI (pick any template) - disabled until XML selected
        self.btn_alte = ttk.Button(main_frame, text="CERERI", command=self.select_and_generate_custom, state="disabled")
        self.btn_alte.grid(row=2, column=0, padx=6, pady=6, sticky="ew")

        # Export placeholders button
        self.btn_export = ttk.Button(main_frame, text="Export Placeholders", command=self.export_placeholders, state="disabled")
        self.btn_export.grid(row=4, column=0, columnspan=2, padx=6, pady=6, sticky="ew")

        # Options
        self.save_docx_var = tk.BooleanVar(value=True)
        self.convert_pdf_var = tk.BooleanVar(value=False)
        cb_frame = ttk.Frame(main_frame)
        cb_frame.grid(row=5, column=0, columnspan=4, pady=(6,0), sticky="w")
        ttk.Checkbutton(cb_frame, text="Save completed as Word (.docx)", variable=self.save_docx_var).pack(anchor="w")
        ttk.Checkbutton(cb_frame, text="Also convert to PDF (requires MS Word)", variable=self.convert_pdf_var).pack(anchor="w")

        ttk.Label(main_frame, text="Templates expected: a Word document named exactly as the button in the selected folder.\nIf missing you'll be asked to locate it.", justify="left").grid(row=6, column=0, columnspan=4, pady=(8,0))

        # Status bar
        status = ttk.Label(root, textvariable=self.status_var, relief="sunken", anchor="w")
        status.pack(side="bottom", fill="x")


    def select_xml(self):
        path = filedialog.askopenfilename(filetypes=[("XML files", "*.xml")])
        if path:
            self.xml_file_path.set(path)
            # enable action buttons once an XML is selected
            self.btn_export.config(state="normal")
            self.btn_alte.config(state="normal")
            self.set_status(f"Selected XML: {os.path.basename(path)}")

    def select_template_folder(self):
        folder = filedialog.askdirectory(title="Select folder containing Word templates")
        if folder:
            self.template_dir = folder
            self.template_folder_var.set(folder)
            self.set_status(f"Template folder: {folder}")

    def open_template_folder(self):
        if os.path.isdir(self.template_dir):
            try:
                os.startfile(self.template_dir)
            except AttributeError:
                # non-Windows fallback
                try:
                    subprocess.Popen(['xdg-open', self.template_dir])
                except Exception:
                    messagebox.showinfo("Template folder", f"Folder path:\n{self.template_dir}")
        else:
            messagebox.showwarning("Folder not found", "Template folder does not exist.")

    def preview_template(self):
        path = filedialog.askopenfilename(title="Select template to preview", initialdir=self.template_dir, filetypes=[("Word files", ("*.docx", "*.doc")), ("All files", "*.*")])
        if path:
            try:
                os.startfile(path)
            except AttributeError:
                try:
                    subprocess.Popen(['xdg-open', path])
                except Exception:
                    messagebox.showinfo("Preview", f"Selected file:\n{path}")

    def set_status(self, text: str):
        self.status_var.set(text)
        try:
            self.root.update_idletasks()
        except Exception:
            pass

    def generate(self, template_type: str, button_label: str):
        xml_path = self.xml_file_path.get()
        if not xml_path:
            messagebox.showwarning("No XML", "Please select an XML file first.")
            return
        self.set_status("Generating document...")

        # Try to find a template in the selected template folder matching the button label
        candidates = []
        label = button_label
        label_no_trailing_dots = label.rstrip('.')
        for lbl in (label, label_no_trailing_dots):
            for ext in ('.docx', '.doc'):
                candidates.append(os.path.join(self.template_dir, f"{lbl}{ext}"))

        template_path = None
        for p in candidates:
            if os.path.isfile(p):
                template_path = p
                break

        if not template_path:
            messagebox.showinfo("Template not found", f"No template named like '{button_label}' found in the folder.\nPlease locate the template file.")
            template_path = filedialog.askopenfilename(filetypes=[("Word files", ("*.docx", "*.doc")), ("All files", "*.*")])
            if not template_path:
                messagebox.showwarning("No template", "No template selected. Operation cancelled.")
                return

        try:
            data_map = self.parse_projectinfo_xml(xml_path)
        except Exception as e:
            messagebox.showerror("XML parse error", f"Failed to parse XML:\n{e}")
            return

        try:
            doc = Document(template_path)
            self.replace_placeholders_in_doc(doc, data_map)
        except Exception as e:
            messagebox.showerror("Docx error", f"Failed to process template:\n{e}")
            return

        project_id = (data_map.get("PROJECT_ID") or "").strip()
        def sanitize_filename(name: str) -> str:
            invalid = '<>:"/\\|?*'
            for ch in invalid:
                name = name.replace(ch, "_")
            return name.strip() or "UNKNOWN"
        safe_id = sanitize_filename(project_id)
        default_base = f"{safe_id} - {button_label}"

        if not (self.save_docx_var.get() or self.convert_pdf_var.get()):
            messagebox.showwarning("No output selected", "Please select at least one output option (Save DOCX or Convert to PDF).")
            return

        saved_docx_path = None
        tmp_docx = None

        if self.save_docx_var.get():
            save_docx = filedialog.asksaveasfilename(defaultextension=".docx",
                                                     filetypes=[("Word files", "*.docx")],
                                                     title="Save generated Word document as",
                                                     initialfile=f"{default_base}.docx")
            if not save_docx:
                messagebox.showinfo("Cancelled", "Save cancelled.")
                return
            try:
                doc.save(save_docx)
                saved_docx_path = save_docx
            except Exception as e:
                messagebox.showerror("Save error", f"Failed to save Word document:\n{e}")
                return

        if self.convert_pdf_var.get():
            try:
                from docx2pdf import convert as docx2pdf_convert
            except Exception:
                messagebox.showerror("Missing dependency", "docx2pdf is required for PDF conversion. Install with: pip install docx2pdf\nAlso Microsoft Word must be installed on the PC.")
                return

            if saved_docx_path:
                source_docx = saved_docx_path
            else:
                tmp_dir = tempfile.mkdtemp(prefix="archicad_")
                tmp_docx = os.path.join(tmp_dir, f"temp_{template_type}.docx")
                try:
                    doc.save(tmp_docx)
                    source_docx = tmp_docx
                except Exception as e:
                    messagebox.showerror("Save error", f"Failed to save temporary Word document for conversion:\n{e}")
                    try:
                        shutil.rmtree(tmp_dir)
                    except Exception:
                        pass
                    return

            save_pdf = filedialog.asksaveasfilename(defaultextension=".pdf",
                                                    filetypes=[("PDF files", "*.pdf")],
                                                    title="Save generated PDF as",
                                                    initialfile=f"{default_base}.pdf")
            if not save_pdf:
                messagebox.showinfo("Cancelled", "PDF save cancelled.")
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass
                return

            try:
                docx2pdf_convert(source_docx, save_pdf)
            except Exception as e:
                messagebox.showerror("Conversion error", f"Failed to convert to PDF:\n{e}")
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass
                return
            finally:
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass

        msgs = []
        if saved_docx_path:
            msgs.append(f"Word saved to:\n{saved_docx_path}")
        if self.convert_pdf_var.get():
            msgs.append("PDF created.")
        messagebox.showinfo("Success", "\n\n".join(msgs))

    def select_and_generate_custom(self):
        """Use the same selected XML, allow picking any Word template, then save/convert like other buttons."""
        xml_path = self.xml_file_path.get()
        if not xml_path:
            messagebox.showwarning("No XML", "Please select an XML file first.")
            return
        self.set_status("Generating document...")

        template_path = filedialog.askopenfilename(title="Select template file for 'CERERI'",
                                                   filetypes=[("Word files", ("*.docx", "*.doc")), ("All files", "*.*")])
        if not template_path:
            return

        try:
            data_map = self.parse_projectinfo_xml(xml_path)
        except Exception as e:
            messagebox.showerror("XML parse error", f"Failed to parse XML:\n{e}")
            return

        try:
            doc = Document(template_path)
            self.replace_placeholders_in_doc(doc, data_map)
        except Exception as e:
            messagebox.showerror("Docx error", f"Failed to process template:\n{e}")
            return

        tpl_name = os.path.splitext(os.path.basename(template_path))[0]
        default_base = f"{tpl_name} (CERERI)"

        if not (self.save_docx_var.get() or self.convert_pdf_var.get()):
            messagebox.showwarning("No output selected", "Please select at least one output option (Save DOCX or Convert to PDF).")
            return

        saved_docx_path = None
        tmp_docx = None

        if self.save_docx_var.get():
            save_docx = filedialog.asksaveasfilename(defaultextension=".docx",
                                                     filetypes=[("Word files", "*.docx")],
                                                     title="Save generated Word document as",
                                                     initialfile=f"{default_base}.docx")
            if not save_docx:
                messagebox.showinfo("Cancelled", "Save cancelled.")
                return
            try:
                doc.save(save_docx)
                saved_docx_path = save_docx
            except Exception as e:
                messagebox.showerror("Save error", f"Failed to save Word document:\n{e}")
                return

        if self.convert_pdf_var.get():
            try:
                from docx2pdf import convert as docx2pdf_convert
            except Exception:
                messagebox.showerror("Missing dependency", "docx2pdf is required for PDF conversion. Install with: pip install docx2pdf\nAlso Microsoft Word must be installed on the PC.")
                return

            if saved_docx_path:
                source_docx = saved_docx_path
            else:
                tmp_dir = tempfile.mkdtemp(prefix="archicad_")
                tmp_docx = os.path.join(tmp_dir, "temp_cereri.docx")
                try:
                    doc.save(tmp_docx)
                    source_docx = tmp_docx
                except Exception as e:
                    messagebox.showerror("Save error", f"Failed to save temporary Word document for conversion:\n{e}")
                    try:
                        shutil.rmtree(tmp_dir)
                    except Exception:
                        pass
                    return

            save_pdf = filedialog.asksaveasfilename(defaultextension=".pdf",
                                                    filetypes=[("PDF files", "*.pdf")],
                                                    title="Save generated PDF as",
                                                    initialfile=f"{default_base}.pdf")
            if not save_pdf:
                messagebox.showinfo("Cancelled", "PDF save cancelled.")
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass
                return

            try:
                docx2pdf_convert(source_docx, save_pdf)
            except Exception as e:
                messagebox.showerror("Conversion error", f"Failed to convert to PDF:\n{e}")
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass
                return
            finally:
                if tmp_docx:
                    try:
                        shutil.rmtree(os.path.dirname(tmp_docx))
                    except Exception:
                        pass

        msgs = []
        if saved_docx_path:
            msgs.append(f"Word saved to:\n{saved_docx_path}")
        if self.convert_pdf_var.get():
            msgs.append("PDF created.")
        messagebox.showinfo("Success", "\n\n".join(msgs))

    def export_placeholders(self):
        xml_path = self.xml_file_path.get()
        if not xml_path:
            messagebox.showwarning("No XML", "Please select an XML file first.")
            return

        try:
            tree = ET.parse(xml_path)
            root = tree.getroot()
        except Exception as e:
            messagebox.showerror("XML parse error", f"Failed to parse XML:\n{e}")
            return

        lines = []
        def process_group(group):
            for item in group:
                db = item.find('DBKey')
                ui = item.find('UIKey')
                val = item.find('value')
                if db is not None and db.text and db.text.strip():
                    dbk = db.text.strip()
                    uikey = (ui.text or "").strip() if ui is not None else ""
                    value = (val.text or "").strip() if val is not None else ""
                    lines.append(f"{{{{{dbk}}}}}  # {uikey}  => {value}")

        fixkeys = root.find('FixKeys')
        if fixkeys is not None:
            process_group(fixkeys)
        customkeys = root.find('CustomKeys')
        if customkeys is not None:
            process_group(customkeys)

        if not lines:
            for db in root.findall('.//DBKey'):
                if db is not None and db.text and db.text.strip():
                    dbk = db.text.strip()
                    lines.append(f"{{{{{dbk}}}}}")

        if not lines:
            messagebox.showinfo("No keys", "No DBKey entries found in the XML.")
            return

        save_path = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("Text files", "*.txt")], title="Save placeholders as")
        if not save_path:
            messagebox.showinfo("Cancelled", "Operation cancelled.")
            return

        try:
            with open(save_path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))
        except Exception as e:
            messagebox.showerror("File error", f"Failed to write file:\n{e}")
            return

        messagebox.showinfo("Exported", f"Placeholders exported to:\n{save_path}")

    def parse_projectinfo_xml(self, xml_path: str) -> dict:
        tree = ET.parse(xml_path)
        root = tree.getroot()
        result = {}

        fixkeys = root.find('FixKeys')
        if fixkeys is not None:
            for item in fixkeys:
                db = item.find('DBKey')
                val = item.find('value')
                if db is not None:
                    key = (db.text or "").strip()
                    value = (val.text or "").strip() if val is not None else ""
                    if key:
                        result[key] = value

        customkeys = root.find('CustomKeys')
        if customkeys is not None:
            for item in customkeys:
                db = item.find('DBKey')
                val = item.find('value')
                if db is not None:
                    key = (db.text or "").strip()
                    value = (val.text or "").strip() if val is not None else ""
                    if key:
                        result[key] = value

        for child in root:
            if child.tag not in ('FixKeys', 'CustomKeys'):
                txt = (child.text or "").strip()
                if child.tag and txt and child.tag not in result:
                    result[child.tag] = txt

        return result

    def replace_placeholders_in_doc(self, doc: "Document", mapping: dict):
        import re
        pattern = re.compile(r"\{\{\s*([^}]+?)\s*\}\}")

        def replace_in_para(para):
            full = "".join((r.text or "") for r in para.runs)
            if not full:
                return
            # check if any placeholder present
            if not pattern.search(full):
                return

            # split into text / placeholder chunks
            parts = []
            last = 0
            for m in pattern.finditer(full):
                if m.start() > last:
                    parts.append(("text", full[last:m.start()]))
                parts.append(("ph", m.group(1)))  # placeholder key without braces
                last = m.end()
            if last < len(full):
                parts.append(("text", full[last:]))

            # sample run to copy basic formatting
            sample = para.runs[0] if para.runs else None

            # clear existing runs
            for r in para.runs:
                r.text = ""

            # rebuild runs: normal text as-is, placeholder replacements bolded
            for kind, val in parts:
                if kind == "text":
                    run = para.add_run(val)
                    if sample is not None:
                        try:
                            run.font.name = sample.font.name
                            run.font.size = sample.font.size
                            run.italic = sample.italic
                            run.underline = sample.underline
                        except Exception:
                            pass
                else:  # placeholder
                    repl = mapping.get(val, "")
                    # If placeholder has no value, substitute a visible placeholder
                    if isinstance(repl, str):
                        repl = repl.strip()
                    if not repl:
                        repl = " - "
                    run = para.add_run(repl)
                    run.bold = True
                    if sample is not None:
                        try:
                            run.font.name = sample.font.name
                            run.font.size = sample.font.size
                            run.italic = sample.italic
                            run.underline = sample.underline
                        except Exception:
                            pass

        for para in doc.paragraphs:
            replace_in_para(para)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        replace_in_para(para)

        for sec in doc.sections:
            try:
                for para in sec.header.paragraphs:
                    replace_in_para(para)
            except Exception:
                pass
            try:
                for para in sec.footer.paragraphs:
                    replace_in_para(para)
            except Exception:
                pass

if __name__ == "__main__":
    root = tk.Tk()
    app = ArchiCADDocTool(root)
    root.mainloop()