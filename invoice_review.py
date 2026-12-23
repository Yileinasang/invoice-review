"""Local, label-based invoice review. One invoice per PDF."""
import re
import sys
from pathlib import Path
from datetime import datetime, date
from collections import defaultdict
from decimal import Decimal
from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font

ROOT = Path(__file__).resolve().parent
LABELS = {
    "Supplier": ("Supplier", "Vendor"),
    "Invoice ID": ("Invoice No", "Invoice ID", "Invoice #"),
    "Date": ("Invoice Date", "Issued"),
    "Subtotal": ("Subtotal", "Net"),
    "Tax": ("Tax", "Sales Tax"),
    "Total": ("Total", "Invoice Total"),
}

def parse(text):
    fields, errors = {}, []
    if not text.strip():
        return {}, ["No text / OCR required"]
    for key, labels in LABELS.items():
        values = []
        for line in text.splitlines():
            label, sep, value = line.partition(":")
            if sep and label.strip().casefold() in [x.casefold() for x in labels]:
                values.append(" ".join(value.split()))
        if len(values) != 1 or not values[0]:
            errors.append(("Ambiguous " if len(values)>1 else "Missing ")+key)
            continue
        val = values[0]
        if key == "Date":
            for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
                try:
                    val = datetime.strptime(val,fmt).date()
                    break
                except ValueError:
                    pass
            else:
                errors.append("Invalid date")
        if key in ("Subtotal","Tax","Total"):
            if re.fullmatch(r'USD *(?:[0-9]{1,11}|[0-9]{1,3}(?:,[0-9]{3}){1,2})\.[0-9]{2}',val):
                val = Decimal(val[3:].replace(",","").strip())
            else:
                errors.append("Check currency or format: "+key)
        fields[key] = val
    if all(isinstance(fields.get(k),Decimal) for k in ("Subtotal","Tax","Total")):
        if fields["Subtotal"] + fields["Tax"] != fields["Total"]:
            errors.append("Subtotal + tax differs from total")
    return fields, errors

def read_pdf(path):
    try:
        with path.open("rb") as f:
            doc = PdfReader(f)
            if doc.is_encrypted:
                return {}, ["Encrypted PDF"]
            return parse("\n".join(p.extract_text() or "" for p in doc.pages))
    except Exception as exc:
        return {}, ["Unreadable PDF: "+type(exc).__name__]

def classify(paths):
    groups = defaultdict(list)
    results = []
    for path in sorted(paths):
        fields, errors = read_pdf(path)
        item = (path.name, fields, errors)
        results.append(item)
        if fields.get("Supplier") and fields.get("Invoice ID"):
            key = tuple(fields[k].casefold() for k in ("Supplier","Invoice ID"))
            groups[key].append(item)
    for items in groups.values():
        if len(items)<2:
            continue
        variants = {tuple(data.get(k) for k in ("Date","Subtotal","Tax","Total"))
                    for _,data,_ in items}
        if len(variants)>1 or any(errors for _,_,errors in items):
            for _,_,errors in items:
                errors.append("Conflicting or incomplete ID group")
        else:
            for _,_,errors in items[1:]:
                errors.append("Duplicate of "+items[0][0])
    return results

def process(folder):
    paths = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower()==".pdf"]
    if not paths:
        raise ValueError("No PDF files in this folder.")
    results = classify(paths)
    book = Workbook()
    book.remove(book.active)
    counts = []
    for review, title, color in [(False,"Accepted","126657"), (True,"Review","9B4122")]:
        sheet = book.create_sheet(title)
        sheet.freeze_panes="B2"
        sheet.sheet_view.showGridLines=False
        sheet.sheet_properties.tabColor=color
        rows=[["Source PDF",*LABELS,"Reason" if review else "Status"]]
        for name, fields, errors in results:
            if bool(errors)==review:
                rows.append([name,*(fields.get(k) for k in LABELS),"; ".join(errors) or "Passed"])
        counts.append(len(rows)-1)
        for col,width in zip("ABCDEFGH",[28,27,18,19,18,16,18,66]):
            sheet.column_dimensions[col].width=width
        for i,row in enumerate(rows,1):
            sheet.row_dimensions[i].height=23
            for j,value in enumerate(row,1):
                c=sheet.cell(i,j,value)
                if isinstance(value,str):
                    c.data_type="s"
                elif isinstance(value,date):
                    c.number_format="yyyy-mm-dd"
                elif isinstance(value,Decimal):
                    c.number_format='"USD "#,##0.00'
                c.font=Font(name="Calibri",size=11,bold=i==1,color="FFFFFF" if i==1 else "1C3347")
                c.fill=PatternFill("solid",fgColor=color if i==1 else ("EDF4F6" if i%2==0 else "FFFFFF"))
        sheet.auto_filter.ref=sheet.dimensions
    output=folder/("InvoiceReview_"+datetime.now().strftime("%Y%m%d_%H%M%S_%f")+".xlsx")
    with output.open("xb") as stream:
        book.save(stream)
    return output, f"{counts[0]} accepted   /   {counts[1]} for review"

def desktop():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root=tk.Tk()
    root.title("Invoice Review")
    def start(sample=False):
        folder=ROOT/"samples" if sample else filedialog.askdirectory()
        if folder:
            try:
                output,counts=process(Path(folder))
                messagebox.showinfo("Workbook saved",counts+"\n\n"+str(output))
            except Exception as exc:
                messagebox.showerror("Could not finish",str(exc))
    tk.Label(root,text="Invoice Review",fg="#126657",font=("Segoe UI",22,"bold")).pack(pady=18)
    tk.Label(root,text="Text PDFs   /   USD   /   One invoice per file").pack(padx=45)
    tk.Button(root,text="Select PDF folder",width=26,command=start).pack(pady=12)
    tk.Button(root,text="Run sample",width=26,command=lambda:start(True)).pack(pady=(0,20))
    root.mainloop()

if __name__=="__main__":
    if len(sys.argv)==1:
        desktop()
    else:
        print(*process(ROOT/"samples" if sys.argv[1]=="--demo" else Path(sys.argv[1])))
