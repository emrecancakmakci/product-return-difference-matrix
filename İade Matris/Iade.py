import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import tkinter as tk
from tkinter import filedialog, messagebox


def process_files():

    t52_path = filedialog.askopenfilename(title="select axata T52 file", filetypes=[("Excel files", "*.xlsx")])
    s311_path = filedialog.askopenfilename(title="select sap 311 file", filetypes=[("Excel files", "*.xlsx")])

    if not t52_path or not s311_path:
        messagebox.showerror("Error", "You must select the all files")
        return

# Due to the Turkish interface output, the names of the 'df columns' are in Turkish in these lines.
    t52 = pd.read_excel(t52_path)
    t52["Giriş tarihi"] = pd.to_datetime(t52["Giriş tarihi"], format="%d.%m.%Y %H:%M:%S", dayfirst=True)
    t52["Tarih"] = t52["Giriş tarihi"].dt.date
    t52 = t52[["Tarih", "SKU kodu", "SKU tanımı", "Giriş miktarı"]]


    t52_names = t52[["SKU kodu", "SKU tanımı"]].drop_duplicates().set_index("SKU kodu")

    t52_pivot = pd.pivot_table(
        t52,
        index="SKU kodu",
        values="Giriş miktarı",
        columns="Tarih",
        aggfunc="sum",
        margins=True,
        margins_name="Toplam T52_a",
        fill_value=0
    )


    s311 = pd.read_excel(s311_path)
    s311["Malzeme"] = s311["Malzeme"].str.replace("-", "")
    s311["Malzeme"] = s311["Malzeme"].str[1:]
    s311["Malzeme"] = s311["Malzeme"].astype("Int64")
    s311["Miktar"] = s311["Miktar"].astype(str).str.replace("-", "").astype(float).astype(int)
    s311["Tarih"] = s311["Giriş tarihi"].dt.date
    s311 = s311.rename(columns={"Malzeme": "SKU kodu", "Malzeme kısa metni": "SKU tanımı", "Miktar": "Giriş miktarı"})
    s311 = s311[["Tarih", "SKU kodu", "SKU tanımı", "Giriş miktarı"]]


    s311_names = s311[["SKU kodu", "SKU tanımı"]].drop_duplicates().set_index("SKU kodu")

    s311_pivot = pd.pivot_table(
        s311,
        index="SKU kodu",
        values="Giriş miktarı",
        columns="Tarih",
        aggfunc="sum",
        margins=True,
        margins_name="Toplam 311_s",
        fill_value=0
    )


    merged = t52_pivot.join(s311_pivot, how="outer", lsuffix="_a", rsuffix="_s").fillna(0)


    merged = merged.join(t52_names, how="left")
    merged = merged.join(s311_names, how="left", rsuffix="_311")

    merged["SKU tanımı"] = merged["SKU tanımı"].fillna(merged["SKU tanımı_311"])
    merged = merged.drop(columns=["SKU tanımı_311"])


    cols = merged.columns.tolist()
    cols = ["SKU tanımı"] + [c for c in cols if c != "SKU tanımı"]
    merged = merged[cols]



    save_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel files", "*.xlsx")],
                                             title="Select the files to save")
    if not save_path:
        return

    with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
        merged.to_excel(writer, sheet_name="Comparison")


    wb = load_workbook(save_path)
    ws = wb["Comparison"]

    blue_fill = PatternFill(start_color="79BBFC", end_color="79BBFC", fill_type="solid")
    grey_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    for cell in ws[1]:
        if "_a" in str(cell.value):
            cell.fill = blue_fill
        elif "_s" in str(cell.value):
            cell.fill = grey_fill

    wb.save(save_path)
    messagebox.showinfo("Successful", "A comparison matrix was created and saved. ")
    root.destroy()



root = tk.Tk()
root.title("Create a comparison matrix for return transaction. ")
root.geometry("400x200")

label = tk.Label(root, text="Select the SAP 311 and Axata T52 transaction log files. ", wraplength=350)
label.pack(pady=20)

button = tk.Button(root, text="Select the files and create a matrix. ", command=process_files)
button.pack(pady=20)

root.mainloop()
