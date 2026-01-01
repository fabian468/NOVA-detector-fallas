import pandas as pd
from tkinter import Tk, filedialog

root = Tk()
root.withdraw()


file1 = filedialog.askopenfilename(title="Seleccione Historico")
file2 = filedialog.askopenfilename(title="Seleccione Reporte Fallas")

df1 = pd.read_excel(file1, sheet_name=0).iloc[:, :3]
df2 = pd.read_excel(file2, sheet_name=0).iloc[:, :3]


df3 = df1.merge(df2.drop_duplicates(),
                how="left",
                indicator=True)

df3 = df3[df3["_merge"] == "left_only"].drop(columns="_merge")


save_path = filedialog.asksaveasfilename(
    defaultextension=".xlsx",
    filetypes=[("Excel files", "*.xlsx")]
)

df3.to_excel(save_path, index=False)

print("Listo")
