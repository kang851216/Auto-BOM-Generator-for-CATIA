import os
from re import I
import sys
import threading
from queue import Empty, Queue
import pythoncom
import pywintypes
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from openpyxl import Workbook
from openpyxl.styles import Border, Side, PatternFill, Font, Alignment
from datetime import datetime

sys.path.insert(0, os.path.abspath('..\\pycatia'))

from pycatia import catia
from pycatia.enumeration.enumeration_types import cat_work_mode_type
from pycatia.exception_handling.exceptions import CATIAApplicationException


class excel:
    def __init__(self, output_path):
        self.wb = Workbook()
        self.output_path = output_path
        self.ws = self.wb.create_sheet("开料与加工清单",0)
        self.ds = self.wb.create_sheet("图纸清单",1)
        
        self.ws['A1'].value = "编号"
        #self.ws.merge_cells('B5:G5')
        #self.ws.merge_cells('N5:S5')
        self.ws['B1'].value = "图号"
        self.ws['H1'].value = "类型"
        self.ws['I1'].value = "材质"
        self.ws['J1'].value = "规格"
        self.ws['K1'].value = "（长）"
        self.ws['L1'].value = "（宽）"
        self.ws['M1'].value = "（后）"
        self.ws['N1'].value = "重量(kg)"
        self.ws['O1'].value = "总量"
        self.ws['U1'].value = "加工方式#1"
        self.ws['V1'].value = "加工方式#2"
        self.ws['W1'].value = "备注"
        self.ws.merge_cells('B1:G1')
        self.ws.merge_cells('O1:T1')

        self.ws['B1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['H1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['I1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['J1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['K1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['L1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['M1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['N1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['O1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['U1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['V1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['W1'].alignment = Alignment(horizontal="center", vertical="center")
    
        
        self.ws.column_dimensions['A'].width = 5
        self.ws.column_dimensions['B'].width = 10
        self.ws.column_dimensions['C'].width = 10
        self.ws.column_dimensions['D'].width = 10
        self.ws.column_dimensions['E'].width = 10
        self.ws.column_dimensions['F'].width = 10
        self.ws.column_dimensions['G'].width = 10
        self.ws.column_dimensions['H'].width = 9
        self.ws.column_dimensions['I'].width = 12
        self.ws.column_dimensions['J'].width = 30
        self.ws.column_dimensions['K'].width = 7
        self.ws.column_dimensions['L'].width = 7
        self.ws.column_dimensions['M'].width = 7
        self.ws.column_dimensions['N'].width = 10
        self.ws.column_dimensions['O'].width = 3
        self.ws.column_dimensions['P'].width = 3
        self.ws.column_dimensions['Q'].width = 3
        self.ws.column_dimensions['R'].width = 3
        self.ws.column_dimensions['S'].width = 3
        self.ws.column_dimensions['T'].width = 3
        self.ws.column_dimensions['U'].width = 12
        self.ws.column_dimensions['V'].width = 12
        self.ws.column_dimensions['W'].width = 12
        #self.ws.column_dimensions['X'].width = 9
        #self.ws.merge_cells('A1:X2')
        #self.ws['A1'] = "开工与加工清单"
        #self.ws['A3'] = "工号"
        #self.ws['A4'] = "更新日期"
        #self.ws['W3'] = "模型"
        #self.ws['W4'] = "编写人"

        self.ds['A2'].value = "编号"
        self.ds['B2'].value = "类型"
        self.ds['C2'].value = "图号"
        self.ds['D2'].value = "图"
        self.ds['E2'].value = "幅"
        self.ds['F2'].value = "页数"
        self.ds['G2'].value = "版本"
        self.ds['H2'].value = "总生产数量"

        self.ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['B1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['C1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['D1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['E1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['F1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['G1'].alignment = Alignment(horizontal="center", vertical="center")
        self.ws['H1'].alignment = Alignment(horizontal="center", vertical="center")

        self.ds.column_dimensions['A'].width = 4.5
        self.ds.column_dimensions['B'].width = 8
        self.ds.column_dimensions['C'].width = 15
        self.ds.column_dimensions['D'].width = 3
        self.ds.column_dimensions['E'].width = 3
        self.ds.column_dimensions['F'].width = 4.5
        self.ds.column_dimensions['G'].width = 4.5
        self.ds.column_dimensions['H'].width = 11

    def input(self, input_row, input_column, input_value):
        self.ws.cell(row=input_row, column=input_column).value = input_value

    def save_excel(self):
        self.wb.save(self.output_path)

class process:
    def __init__(self, output_path, logger=None):
        self.iteration = 2
        self.blank = "  "
        self.excel = excel(output_path)
        self.fillrowno = 1
        self.partlist = []
        self.logger = logger or (lambda message: None)

    def log(self, message):
        self.logger(message)

    def get_part_number(self, target_obj):
        try:
            return target_obj.part_number
        except (pywintypes.com_error, CATIAApplicationException):
            self.log("Skip broken link item")
            return None

    def should_process(self, target_obj):
        return bool(self.get_part_number(target_obj))

    def prod_process(self, obje, current_layer, quantity):
        self.iteration += 1
        self.excel.input(self.iteration, 1, self.iteration-1)
        self.excel_write(self.iteration, current_layer, obje)
        self.excel.input(self.iteration, current_layer+13, quantity)
        self.log("Add item: " + str(obje.part_number))
        return self.iteration

    def quantity_update(self, row_number, current_layer, quantity):
        self.excel.input(row_number, current_layer+13, quantity)

    def walk_products(self, parent_obj, current_layer):
        part_counts = {}
        row_by_part = {}

        for child_obj in parent_obj.products:
            part_number = self.get_part_number(child_obj)
            if not part_number:
                continue

            part_counts[part_number] = part_counts.get(part_number, 0) + 1

            if part_number not in row_by_part:
                row_by_part[part_number] = self.prod_process(child_obj, current_layer, part_counts[part_number])
                if child_obj.is_catproduct():
                    self.log("Walk assembly: " + str(part_number))
                    self.walk_products(child_obj, current_layer + 1)
            else:
                self.quantity_update(row_by_part[part_number], current_layer, part_counts[part_number])

    def count_part_occurrences(self, parent_obj, drawing_no):
        qty = 0

        for child_obj in parent_obj.products:
            part_number = self.get_part_number(child_obj)
            if not part_number:
                continue

            if drawing_no in part_number:
                qty += 1

            if child_obj.is_catproduct():
                qty += self.count_part_occurrences(child_obj, drawing_no)

        return qty

    def excel_write(self, rowno, columnno, target_obj):
        weight = round(target_obj.analyze.mass,2)
        partno = target_obj.part_number
        definition = target_obj.definition
        self.excel.input(rowno, columnno, partno)
        self.excel.input(rowno, 14, weight)
        category = " "
        definition_text = " "
        if target_obj.is_catpart():
            part_parameters = target_obj.parameters
            
            if part_parameters.is_parameter("Material"):
                materialv = part_parameters.item("Material").value
            if part_parameters.is_parameter("THK"):
                thkv = round(part_parameters.item("THK").value,1)
            if part_parameters.is_parameter("W"):
                Wid = part_parameters.item("W").value
            if part_parameters.is_parameter("L"):
                Len = float(part_parameters.item("L").value)
            if part_parameters.is_parameter("D_in"):
                D_inv = float(part_parameters.item("D_in").value)
            if part_parameters.is_parameter("D_out"):
                Diav = float(part_parameters.item("D_out").value)
            if part_parameters.is_parameter("D"):
                Diav = float(part_parameters.item("D").value)
            if part_parameters.is_parameter("A"):
                Ah = part_parameters.item("A").value
            if part_parameters.is_parameter("B"):
                Bh = part_parameters.item("B").value
            if part_parameters.is_parameter("t"):
                tv = part_parameters.item("t").value
            if part_parameters.is_parameter("model"):
                model = part_parameters.item("model").value
            if part_parameters.is_parameter("Model"):
                model = part_parameters.item("Model").value            

            if part_parameters.is_parameter("W"):
                if part_parameters.is_parameter("L"):
                    if part_parameters.is_parameter("THK"):
                        category = "钢板"
                        definition_text = str(category) + " " + str(int(thkv)) + "THK" + "x" + str(int(Wid))  + "x"+ str(int(Len)) 
            elif part_parameters.is_parameter("D_in"):
                if part_parameters.is_parameter("D_out"):
                    if part_parameters.is_parameter("L"):
                        category = "圆管"
                        definition_text = str(category) + " " + str(int(Diav))  + "x" + str(int(D_inv)) + "x" + "L=" + str(int(Len)) 
                    elif part_parameters.is_parameter("THK"):
                        category = "钢板"
                        definition_text = str(category) + " " + str(int(thkv)) + "THK" + "x" + str(int(Diav))  
            elif part_parameters.is_parameter("D"):
                if part_parameters.is_parameter("THK"):
                        category = "钢板"
                        definition_text = str(category) + " " + str(int(thkv)) + "THK" + "x" + str(int(Diav))              
                elif part_parameters.is_parameter("L"):
                    category = "圆钢"
                    definition_text = str(category) + " " + "D" + str(int(Diav))  + "x" + "L=" + str(int(Len)) 
            elif part_parameters.is_parameter("D_out"): 
                if part_parameters.is_parameter("THK"):
                    category = "钢板"
                    definition_text = str(category) + " " + str(int(thkv)) + "THK" + "x" + str(int(Diav)) 
                elif part_parameters.is_parameter("L"):
                    category = "圆钢"
                    definition_text = str(category) + " " + "D" + str(int(Diav))  + "x" + "L=" + str(int(Len))   
            
            elif part_parameters.is_parameter("A"):
                if part_parameters.is_parameter("t"):
                    if part_parameters.is_parameter("B"):
                        category = "扁通"
                        definition_text = str(model) + "," + "L=" + str(int(Len)) 
                    else:
                        category = "方通"
                        definition_text = str(model) + "," + "L=" + str(int(Len)) 
            
            elif "角钢" in definition:
                category = "角钢"
                if part_parameters.is_parameter("model"):
                    definition_text = str(model) + "," + "L=" + str(int(Len))
                elif part_parameters.is_parameter("Model"):
                    definition_text = str(model) + "," + "L=" + str(int(Len))
            
            elif "槽钢" in definition:
                category = "槽钢"
                if part_parameters.is_parameter("model"):
                    definition_text = str(model) + "," + "L=" + str(int(Len))
                elif part_parameters.is_parameter("Model"):
                    definition_text = str(model) + "," + "L=" + str(int(Len))
            else :
                category = "其他"
                definition_text = target_obj.definition
            
            '''
            elif "扁通" in definition:
                category = "扁通"
                if part_parameters.is_parameter("Model"):
                    definition_text = str(category) + str(model) + "L=" + str(int(Len)) + "mm"
                else:
                    definition_text = target_obj.definition
            elif "圆通" in definition:
                category = "圆通"
                if part_parameters.is_parameter("Model"):
                    definition_text = str(category) + str(model) + "L=" + str(int(Len)) + "mm"
                else:
                    definition_text = target_obj.definition
            elif "方通" in definition:
                category = "方通"
                if part_parameters.is_parameter("Model"):
                    definition_text = str(category) + str(model) + "L=" + str(int(Len)) + "mm"
                else:
                    definition_text = target_obj.definition
            elif "钢板" in definition:
                category = "钣金"
            '''
            
            self.excel.input(rowno, 8, category)
            
            if part_parameters.is_parameter("L"):
                self.excel.input(rowno, 11, Len)
            
            if part_parameters.is_parameter("W"):
                self.excel.input(rowno, 12, Wid)
            
            if part_parameters.is_parameter("THK"): 
                self.excel.input(rowno, 13, thkv)
            elif part_parameters.is_parameter("t"):
                self.excel.input(rowno, 13, tv) 
            
            
            
            if part_parameters.is_parameter("Material"):
                self.excel.input(rowno, 9, materialv)
        
            self.excel.input(rowno, 10, definition_text)
        
        else:
            category = "组装件"
            self.excel.input(rowno, 8, category)
            self.excel.input(rowno, 10, definition_text)


def export_bom(catproduct_path, logger):
    stime = datetime.now()
    logger("Start Time: " + stime.strftime("%H:%M:%S"))
    logger("Connecting to CATIA")

    caa = catia()
    documents = caa.documents
    logger("Opening file: " + catproduct_path)
    document = documents.open(catproduct_path)
    product = document.product
    product.apply_work_mode(cat_work_mode_type.index("DESIGN_MODE"))

    output_path = os.path.join(os.path.dirname(catproduct_path), "BOM and process list.xlsx")
    p = process(output_path, logger=logger)
    root_part_number = p.get_part_number(product) or os.path.splitext(os.path.basename(catproduct_path))[0]

    p.excel.input(2, 2, root_part_number)
    p.excel.input(2, 1, 1)
    logger("Scanning product structure")
    p.walk_products(product, 3)
    p.excel.save_excel()

    drawinglist = []
    max_row = int(p.excel.ws.max_row)
    logger("Building drawing list")
    for r in range(2, max_row):
        for c in range(2, 6):
            drawingno = p.excel.ws.cell(r, c).value
            if drawingno not in drawinglist and drawingno is not None:
                drawinglist.append(drawingno)

    drawinglist.sort()
    for i in range(0, len(drawinglist)):
        p.excel.ds.cell(row=i+3, column=1).value = i+1
        p.excel.ds.cell(row=i+3, column=3).value = drawinglist[i]
        p.excel.ds.cell(row=i+3, column=4).value = "A"
        p.excel.ds.cell(row=i+3, column=5).value = "3"
        p.excel.ds.cell(row=i+3, column=7).value = "A"

    max_row = int(p.excel.ds.max_row)
    logger("Calculating drawing quantities")
    for ii in range(2, max_row):
        dwgno = str(p.excel.ds.cell(row=ii+1, column=3).value)
        logger("Count drawing: " + dwgno)
        qty = p.count_part_occurrences(product, dwgno)
        p.excel.ds.cell(row=ii+1, column=8).value = qty

    p.excel.save_excel()
    etime = datetime.now()
    logger("End Time: " + etime.strftime("%H:%M:%S"))
    logger("Saved Excel: " + output_path)
    return output_path


class BomApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CATIA Auto BOM Generator")
        self.root.geometry("820x560")

        self.file_path_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Select a CATProduct file.")
        self.log_queue = Queue()
        self.is_running = False

        self.build_ui()
        self.root.after(100, self.flush_logs)

    def build_ui(self):
        container = tk.Frame(self.root, padx=12, pady=12)
        container.pack(fill="both", expand=True)

        top_frame = tk.Frame(container)
        top_frame.pack(fill="x")

        tk.Label(top_frame, text="CATProduct File:").pack(anchor="w")

        entry_frame = tk.Frame(top_frame)
        entry_frame.pack(fill="x", pady=(6, 10))

        self.path_entry = tk.Entry(entry_frame, textvariable=self.file_path_var)
        self.path_entry.pack(side="left", fill="x", expand=True)

        self.browse_button = tk.Button(entry_frame, text="Browse", width=12, command=self.browse_file)
        self.browse_button.pack(side="left", padx=(8, 0))

        self.run_button = tk.Button(top_frame, text="Run", width=12, command=self.start_run)
        self.run_button.pack(anchor="w")

        tk.Label(top_frame, textvariable=self.status_var, anchor="w").pack(fill="x", pady=(10, 10))

        tk.Label(container, text="Process Log:").pack(anchor="w")

        self.log_widget = ScrolledText(container, wrap="word", state="disabled", height=24)
        self.log_widget.pack(fill="both", expand=True, pady=(6, 0))

    def browse_file(self):
        selected_path = filedialog.askopenfilename(
            title="Select CATProduct file",
            filetypes=[("CATProduct files", "*.CATProduct"), ("All files", "*.*")],
        )
        if selected_path:
            self.file_path_var.set(selected_path)

    def start_run(self):
        if self.is_running:
            return

        catproduct_path = self.file_path_var.get().strip()
        if not catproduct_path:
            messagebox.showerror("Missing File", "Select a CATProduct file first.")
            return

        if not os.path.isfile(catproduct_path):
            messagebox.showerror("File Not Found", "Selected CATProduct file does not exist.")
            return

        self.is_running = True
        self.run_button.config(state="disabled")
        self.browse_button.config(state="disabled")
        self.status_var.set("Running...")
        self.clear_log()
        self.write_log("Run requested")

        worker = threading.Thread(target=self.run_export, args=(catproduct_path,), daemon=True)
        worker.start()

    def run_export(self, catproduct_path):
        pythoncom.CoInitialize()
        try:
            output_path = export_bom(catproduct_path, self.enqueue_log)
            self.log_queue.put(("done", output_path))
        except Exception as exc:
            self.log_queue.put(("error", str(exc)))
        finally:
            pythoncom.CoUninitialize()

    def enqueue_log(self, message):
        self.log_queue.put(("log", message))

    def flush_logs(self):
        try:
            while True:
                item_type, payload = self.log_queue.get_nowait()
                if item_type == "log":
                    self.write_log(payload)
                elif item_type == "done":
                    self.write_log("Completed successfully")
                    self.status_var.set("Completed")
                    messagebox.showinfo("Completed", "Excel saved to:\n" + payload)
                    self.finish_run()
                elif item_type == "error":
                    self.write_log("Error: " + payload)
                    self.status_var.set("Failed")
                    messagebox.showerror("Run Failed", payload)
                    self.finish_run()
        except Empty:
            pass

        self.root.after(100, self.flush_logs)

    def finish_run(self):
        self.is_running = False
        self.run_button.config(state="normal")
        self.browse_button.config(state="normal")

    def clear_log(self):
        self.log_widget.config(state="normal")
        self.log_widget.delete("1.0", tk.END)
        self.log_widget.config(state="disabled")

    def write_log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_widget.config(state="normal")
        self.log_widget.insert(tk.END, "[" + timestamp + "] " + str(message) + "\n")
        self.log_widget.see(tk.END)
        self.log_widget.config(state="disabled")


if __name__ == "__main__":
    root = tk.Tk()
    app = BomApp(root)
    root.mainloop()
