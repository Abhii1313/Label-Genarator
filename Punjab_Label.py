import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os, sys, sqlite3
import reportlab.graphics.barcode.code128
import reportlab.graphics.barcode.code93
import reportlab.graphics.barcode.code39
import reportlab.graphics.barcode.qr
import reportlab.graphics.barcode.ecc200datamatrix
from reportlab.pdfgen import canvas as pdfcanvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.graphics.barcode import code128
from reportlab.lib.units import mm


# --- Paths ---
if getattr(sys, 'frozen', False):
    BASE_PATH = sys._MEIPASS
    SCRIPT_DIR = os.path.dirname(sys.executable)
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_PATH = SCRIPT_DIR
ICON_PATH = os.path.join(BASE_PATH, "Lankesh_label.ico")

# --- Globals ---
df_address = None
df_awb = None
generated_df = None
df_unmatched = None

# --- GUI ---
root = tk.Tk()
root.title("Rosmerta Technologies Limited - Punjab Label Generator - by Lankesh Shelar Version 1.0")
if os.path.exists(ICON_PATH): root.iconbitmap(ICON_PATH)
root.state('zoomed')
root.configure(bg="#f0f4f8")

# --- Tkinter Variables ---
start_card_var = tk.StringVar()
end_card_var = tk.StringVar()
pdf_open_var = tk.BooleanVar(value=True)
label_layout_var = tk.StringVar(value="12 Label")  # default


# --- File Browsing ---
def browse_address_file():
    global df_address, generated_df
    filename = filedialog.askopenfilename(title="Select Address File",
        filetypes=[("Excel Files","*.xlsx *.xls"),("CSV Files","*.csv")])
    if filename:
        address_entry.delete(0,tk.END)
        address_entry.insert(0,filename)
        df_address = pd.read_excel(filename,dtype=str) if filename.endswith((".xlsx",".xls")) else pd.read_csv(filename,dtype=str)
        show_data(df_address)


def browse_awb_file():
    global df_awb, generated_df, df_unmatched
    filename = filedialog.askopenfilename(title="Select AWB File",
        filetypes=[("Excel or CSV Files","*.xlsx *.xls *.csv")])
    if filename:
        awb_entry.delete(0,tk.END)
        awb_entry.insert(0,filename)
        df_awb = pd.read_excel(filename,dtype=str) if filename.endswith((".xlsx",".xls")) else pd.read_csv(filename,dtype=str)
        try:
            if df_address is not None:
                df_address.iloc[:,8] = df_address.iloc[:,8].astype(str).str.strip()  # Address col I
                df_awb.iloc[:,0] = df_awb.iloc[:,0].astype(str).str.strip()  # AWB col A

                merged = pd.merge(df_address, df_awb.iloc[:,[0,2]],
                                  left_on=df_address.columns[8],
                                  right_on=df_awb.columns[0],
                                  how="left")
                merged.rename(columns={merged.columns[-1]:"Card Number"}, inplace=True)

                # --- SORT BY Card Number ---
                merged["Card Number"] = merged["Card Number"].astype(str)
                merged = merged.sort_values(by="Card Number", ascending=True)

                # --- Reset SR.No. from 1 ---
                if "SR.No." in merged.columns:
                    merged["SR.No."] = range(1, len(merged) + 1)

                generated_df = merged.copy()
                df_unmatched = generated_df[generated_df["Card Number"].isna()]
                show_data(generated_df)

                # --- Auto append to central Excel ---
                central_file = os.path.join(SCRIPT_DIR, "IPPB_All_Data.xlsx")
                if os.path.exists(central_file):
                    try:
                        central_df = pd.read_excel(central_file,dtype=str)
                        central_df = pd.concat([central_df, generated_df], ignore_index=True)
                    except:
                        central_df = generated_df.copy()
                else:
                    central_df = generated_df.copy()
                central_df.to_excel(central_file,index=False)
                messagebox.showinfo("AWB Loaded",
                                    f"✅ Matching complete!\nAWB col C added to preview.\n"
                                    f"⚠️ Unmatched rows: {len(df_unmatched)}\n"
                                    f"💾 Data appended to: {central_file}")
            else:
                messagebox.showerror("Error","⚠️ Please load Address File first.")
        except Exception as e:
            messagebox.showerror("Error",f"⚠️ Failed to match!\n{str(e)}")


def browse_label_file():
    global generated_df
    filename = filedialog.askopenfilename(title="Select Label File",
                                          filetypes=[("Excel Files","*.xlsx *.xls"),("CSV Files","*.csv")])
    if filename:
        label_entry.delete(0,tk.END)
        label_entry.insert(0, filename)
        generated_df = pd.read_excel(filename,dtype=str) if filename.endswith((".xlsx",".xls")) else pd.read_csv(filename,dtype=str)

        # --- SORT BY Card Number ---
        if "Card Number" in generated_df.columns:
            generated_df["Card Number"] = generated_df["Card Number"].astype(str)
            generated_df = generated_df.sort_values(by="Card Number", ascending=True)

        # --- Reset SR.No. from 1 ---
        if "SR.No." in generated_df.columns:
            generated_df["SR.No."] = range(1, len(generated_df) + 1)

        show_data(generated_df)
        messagebox.showinfo("Label File Loaded","✅ Label file data loaded into preview!")


# --- Clear Functions ---
def clear_address_file():
    global df_address, generated_df, df_unmatched
    address_entry.delete(0, tk.END)
    df_address = None
    generated_df = None
    df_unmatched = None
    show_data(pd.DataFrame())

def clear_awb_file():
    global df_awb, generated_df, df_unmatched
    awb_entry.delete(0, tk.END)
    df_awb = None
    generated_df = None
    df_unmatched = None
    show_data(pd.DataFrame())

def clear_label_file():
    global generated_df
    label_entry.delete(0, tk.END)
    generated_df = None
    show_data(pd.DataFrame())


# --- Export Excel ---
def export_to_excel():
    if generated_df is None:
        messagebox.showerror("Error","⚠️ No generated data to export."); return
    filename = filedialog.asksaveasfilename(defaultextension=".xlsx",
        filetypes=[("Excel Files","*.xlsx")])
    if filename:
        generated_df.to_excel(filename,index=False)
        messagebox.showinfo("Export Success",f"✅ Data exported to {filename}")


# --- Export Unmatched Rows ---
def export_unmatched_rows():
    global df_unmatched
    if df_unmatched is None or df_unmatched.empty:
        messagebox.showinfo("No Unmatched Rows", "✅ All rows have matched Card Numbers!")
        return
    filename = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                            filetypes=[("Excel Files","*.xlsx")])
    if filename:
        df_unmatched.to_excel(filename, index=False)
        messagebox.showinfo("Export Success", f"✅ Unmatched rows exported to {filename}")


# --- Save DB ---
def save_to_db():
    if generated_df is None:
        messagebox.showerror("Error","⚠️ No data to save."); return
    conn = sqlite3.connect("label_data.db")
    generated_df.to_sql("labels", conn, if_exists="append", index=False)
    conn.close()
    messagebox.showinfo("Database","✅ Data saved to label_data.db")


# --- Show Data in Treeview ---
def show_data(df):
    for row in tree.get_children():
        tree.delete(row)
    try:
        display_cols = list(df.columns)
        tree["columns"] = display_cols
        tree["show"] = "headings"

        style = ttk.Style(); style.theme_use("clam")
        style.configure("Treeview.Heading", font=("Segoe UI",11,"bold"), background="#4a7a8c", foreground="white")
        style.configure("Treeview", font=("Segoe UI",10), rowheight=26, background="#f9fbfd", fieldbackground="#f9fbfd")

        # --- Auto-resize column width ---
        for col in display_cols:
            max_len = max(
                df[col].astype(str).map(len).max() if not df.empty else 0,
                len(col)
            )
            pixel_width = max_len * 8  # approx width in pixels per char
            tree.column(col, width=pixel_width, anchor="w", stretch=False)
            tree.heading(col, text=col, anchor="w")

        # Insert data
        for i,row in df.iterrows():
            tree.insert("", "end", values=list(row), tags=("evenrow" if i%2==0 else "oddrow",))

        tree.tag_configure('evenrow', background='#eef6fb')
        tree.tag_configure('oddrow', background='white')

    except Exception as e:
        print(f"Error displaying data: {e}")

# --- Label PDF Generation (existing) ---
def generate_pdf_labels():
    if generated_df is None:
        messagebox.showerror("Error","⚠️ No data to create labels."); return

    df_to_use = generated_df.copy()
    start_card = start_card_var.get().strip()
    end_card = end_card_var.get().strip()
    if start_card or end_card:
        try:
            df_to_use["Card Number"] = df_to_use["Card Number"].astype(str)
            if start_card: df_to_use = df_to_use[df_to_use["Card Number"] >= start_card]
            if end_card: df_to_use = df_to_use[df_to_use["Card Number"] <= end_card]
            if df_to_use.empty:
                messagebox.showwarning("No Data","⚠️ No rows found for the given Card Number range."); return
        except Exception as e:
            messagebox.showerror("Error", f"⚠️ Invalid range: {str(e)}"); return

    layout_name = label_layout_var.get()
    if layout_name=="21 Label":
        layout={"cols":3,"rows":7,"label_w":6.35*28.35,"label_h":3.81*28.35,
                "top":1.40*28.35,"side":0.90*28.35,"h_pitch":6.61*28.35,"v_pitch":3.81*28.35,
                "line_h":12,"border_color":colors.white,"font_size":10}
    elif layout_name=="2 Label":
        layout={"cols":1,"rows":2,"label_w":18*28.35,"label_h":14*28.35,
                "top":0.7*28.35,"side":1.2*28.35,"h_pitch":18.5*28.35,"v_pitch":14.5*28.35,
                "line_h":15,"border_color":colors.white,"font_size":14}
    elif layout_name=="12 Label":
        layout={"cols":2,"rows":6,"label_w":10*28.35,"label_h":4.4*28.35,
                "top":0.7*28.35,"side":0.38*28.35,"h_pitch":10.20*28.35,"v_pitch":4.68*28.35,
                "line_h":3,"border_color":colors.white,"font_size":7.6}
    else:
        messagebox.showwarning("Not Implemented",f"⚠️ Layout '{layout_name}' not implemented."); return

    filename = filedialog.asksaveasfilename(defaultextension=".pdf",
                                            filetypes=[("PDF Files","*.pdf")])
    if not filename: return

    c = pdfcanvas.Canvas(filename, pagesize=A4)
    col=row=0
    for _,data in df_to_use.iterrows():
        x=layout["side"]+col*layout["h_pitch"]
        y=A4[1]-layout["top"]-(row+1)*layout["v_pitch"]
        c.setStrokeColor(layout["border_color"]); c.rect(x,y,layout["label_w"],layout["label_h"],stroke=1,fill=0)
        line_y=y+layout["label_h"]-10

        if layout_name=="12 Label":
            # Barcode (Address col K)
            try: barcode_val = str(data.iloc[10])
            except: barcode_val=""
            if barcode_val and barcode_val.lower()!="nan":
                try:
                    barcode = code128.Code128(barcode_val, barHeight=10*mm, barWidth=0.5*mm, humanReadable=False)
                    barcode.drawOn(c, x+1, line_y-9*mm)
                    line_y -= 13*mm
                    c.setFont("Helvetica-Bold",8)
                    c.drawString(x+19, line_y, f"Barcode No: {barcode_val}")
                    line_y -= 3*mm
                except: pass

            # Registration No + Card Number
            reg_no = str(data.get("REGN NO",""))
            card_no = str(data.get("Card Number",""))
            c.setFont("Helvetica-Bold",8)
            c.drawString(x+19, line_y, f"Registration No: {reg_no}")
            if card_no and card_no.lower()!="nan":
                card_w = c.stringWidth(card_no, "Helvetica-Bold", 8)
                c.drawString(x + layout["label_w"] - card_w - 10, line_y, card_no)
            line_y -= 2*mm

            # Partition line
            c.setStrokeColor(colors.black); c.setLineWidth(0.3)
            c.line(x+2, line_y, x+layout["label_w"]-2, line_y)
            line_y -= 3*mm

            # Owner + Mobile
            owner_col = next((col for col in data.index if "owner name" in col.lower()), None)
            mobile_col = next((col for col in data.index if "mob" in col.lower()), None)
            owner = str(data.get(owner_col,"")) if owner_col else ""
            mobile = str(data.get(mobile_col,"")) if mobile_col else ""
            if owner or mobile:
                c.setFont("Helvetica",8)
                c.drawString(x+19, line_y, owner)
                if mobile:
                    mob_text = f"(Mob.: {mobile})"
                    mob_w = c.stringWidth(mob_text,"Helvetica",8)
                    c.drawString(x+layout["label_w"]-mob_w-10, line_y, mob_text)
                line_y -= 4*mm

            # Address lines
            for addr_key in ["add1","add2","add3"]:
                col_match = next((col for col in data.index if addr_key in col.lower()), None)
                addr = str(data.get(col_match,"")) if col_match else ""
                c.drawString(x+19, line_y, addr)
                line_y -= 4*mm

            # City + Pincode
            city_col = next((col for col in data.index if "city" in col.lower()), None)
            pin_col = next((col for col in data.index if "pin" in col.lower()), None)
            city = str(data.get(city_col,"")) if city_col else ""
            pincode = str(data.get(pin_col,"")) if pin_col else ""
            c.drawString(x+19, line_y, city)
            if pincode:
                c.setFont("Helvetica",8)
                c.drawString(x+layout["label_w"]-c.stringWidth(f"Pin Code: {pincode}","Helvetica",8)-10, line_y, f"Pin Code: {pincode}")

        col+=1
        if col>=layout["cols"]: col=0; row+=1
        if row>=layout["rows"]: c.showPage(); row=0
    c.save()
    if pdf_open_var.get():
        try: os.startfile(filename)
        except: pass
    messagebox.showinfo("PDF Success",f"✅ Labels PDF generated at {filename}")

# --- Packing List PDF Generation ---
def generate_packing_list_pdf():
    if generated_df is None:
        messagebox.showerror("Error", "⚠️ No data available for packing list."); return

    # Column selection popup
    def create_popup():
        popup = tk.Toplevel(root)
        popup.title("Select Columns for Packing List")
        popup.geometry("400x400")
        popup.grab_set()
        tk.Label(popup, text="Select columns to include in Packing List:", font=("Segoe UI", 10, "bold")).pack(pady=8)

        col_vars = {}
        for col in tree["columns"]:
            var = tk.BooleanVar(value=True)
            tk.Checkbutton(popup, text=col, variable=var, anchor="w").pack(fill="x", padx=12)
            col_vars[col] = var

        def confirm_selection():
            selected_cols = [col for col, var in col_vars.items() if var.get()]
            popup.destroy()
            if not selected_cols:
                messagebox.showwarning("No Columns Selected", "⚠️ Please select at least one column."); return
            generate_pdf(selected_cols)

        tk.Button(popup, text="Generate PDF", bg="#8e44ad", fg="white", command=confirm_selection).pack(pady=12)
        popup.mainloop()

    def generate_pdf(selected_cols):
        import math
        from reportlab.lib.pagesizes import A4, landscape, portrait

        df_to_use = generated_df.copy()

        # Apply Card Number range
        start_card = start_card_var.get().strip()
        end_card = end_card_var.get().strip()
        if start_card or end_card:
            try:
                df_to_use["Card Number"] = df_to_use["Card Number"].astype(str)
                if start_card: df_to_use = df_to_use[df_to_use["Card Number"] >= start_card]
                if end_card: df_to_use = df_to_use[df_to_use["Card Number"] <= end_card]
                if df_to_use.empty:
                    messagebox.showwarning("No Data", "⚠️ No rows found for the given Card Number range.")
                    return
            except Exception as e:
                messagebox.showerror("Error", f"⚠️ Invalid range: {str(e)}")
                return

        filename = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF Files","*.pdf")])
        if not filename: return

        # --- Page setup ---
        col_count = len(selected_cols)
        max_col_width_mm = 50  # max column width in mm
        min_col_width_mm = 20  # min column width in mm

        # Determine if landscape is needed
        if col_count > 5:
            page_size = landscape(A4)
        else:
            page_size = portrait(A4)
        page_width, page_height = page_size

        side_margin = 10*mm
        top_margin = 15*mm
        bottom_margin = 10*mm
        row_height = 10  # approx row height

        # Auto calculate column widths based on max text length
        col_widths = []
        for col in selected_cols:
            max_len = max(df_to_use[col].astype(str).map(len).max(), len(col))
            width_mm = min(max_col_width_mm, max(min_col_width_mm, max_len*2.5))
            col_widths.append(width_mm*mm)
        total_width = sum(col_widths)
        # Scale down proportionally if wider than page
        if total_width + 2*side_margin > page_width:
            scale_factor = (page_width - 2*side_margin) / total_width
            col_widths = [w*scale_factor for w in col_widths]

        c = pdfcanvas.Canvas(filename, pagesize=page_size)
        y = page_height - top_margin
        c.setFont("Helvetica-Bold", 14)
        c.drawString(side_margin, y, "Packing List")
        y -= 20

        # Header row
        c.setFont("Helvetica-Bold", 8)
        x_pos = side_margin
        for idx, col in enumerate(selected_cols):
            c.drawString(x_pos+2, y, str(col))
            x_pos += col_widths[idx]
        y -= row_height
        c.setLineWidth(0.3)
        c.line(side_margin, y+row_height-2, page_width-side_margin, y+row_height-2)
        c.setFont("Helvetica", 8)

        for _, row in df_to_use.iterrows():
            # Check for page overflow
            if y < bottom_margin + row_height:
                c.showPage()
                y = page_height - top_margin
                # Draw header again
                c.setFont("Helvetica-Bold", 8)
                x_pos = side_margin
                for idx, col in enumerate(selected_cols):
                    c.drawString(x_pos+2, y, str(col))
                    x_pos += col_widths[idx]
                y -= row_height
                c.setLineWidth(0.3)
                c.line(side_margin, y+row_height-2, page_width-side_margin, y+row_height-2)
                c.setFont("Helvetica", 8)

            # Draw row data
            x_pos = side_margin
            for idx, col in enumerate(selected_cols):
                val = str(row.get(col,""))
                c.drawString(x_pos+2, y, val)
                x_pos += col_widths[idx]
            y -= row_height

        c.save()
        messagebox.showinfo("PDF Success", f"✅ Packing List PDF generated at {filename}")
        if pdf_open_var.get():
            try: os.startfile(filename)
            except: pass

    create_popup()
    
title_label = tk.Label(root, text="Rosmerta Technologies Limited - DL/RC Label Generator",
                       font=("Segoe UI",16,"bold"), fg="white", bg="#2c3e50", pady=12)
title_label.pack(fill="x")

file_frame = tk.LabelFrame(root, text="Step 1: Load Files", padx=12, pady=12, font=("Segoe UI",11,"bold"))
file_frame.pack(fill="x", padx=15, pady=8)
tk.Label(file_frame,text="📑 Address File:",font=("Segoe UI",10)).grid(row=0,column=0,sticky="w",pady=2)
address_entry = tk.Entry(file_frame,width=60,font=("Segoe UI",10)); address_entry.grid(row=0,column=1,padx=5)
tk.Button(file_frame,text="Browse",command=browse_address_file,bg="#4a7a8c",fg="white").grid(row=0,column=2,padx=5)
tk.Button(file_frame,text="Clear",command=clear_address_file,bg="#c0392b",fg="white").grid(row=0,column=3,padx=5)

tk.Label(file_frame,text="📦 KMS File:",font=("Segoe UI",10)).grid(row=1,column=0,sticky="w",pady=2)
awb_entry = tk.Entry(file_frame,width=60,font=("Segoe UI",10)); awb_entry.grid(row=1,column=1,padx=5)
tk.Button(file_frame,text="Browse",command=browse_awb_file,bg="#4a7a8c",fg="white").grid(row=1,column=2,padx=5)
tk.Button(file_frame,text="Clear",command=clear_awb_file,bg="#c0392b",fg="white").grid(row=1,column=3,padx=5)

tk.Label(file_frame,text="📄 Import Label File:",font=("Segoe UI",10)).grid(row=2,column=0,sticky="w",pady=2)
label_entry = tk.Entry(file_frame,width=60,font=("Segoe UI",10)); label_entry.grid(row=2,column=1,padx=5)
tk.Button(file_frame,text="Browse",command=browse_label_file,bg="#4a7a8c",fg="white").grid(row=2,column=2,padx=5)
tk.Button(file_frame,text="Clear",command=clear_label_file,bg="#c0392b",fg="white").grid(row=2,column=3,padx=5)

# Action frame
action_frame = tk.Frame(root, bg="#f0f4f8"); action_frame.pack(fill="x", padx=15, pady=8)
tk.Button(action_frame,text="💾 Export to Excel",command=export_to_excel,bg="#2980b9",fg="white",width=20).pack(side="left",padx=6)
tk.Button(action_frame,text="🖨️ Generate PDF Labels",command=generate_pdf_labels,bg="#8e44ad",fg="white",width=22).pack(side="left",padx=6)
tk.Button(action_frame,text="💽 Save to DB",command=save_to_db,bg="#27ae60",fg="white",width=16).pack(side="left",padx=6)
tk.Button(action_frame,text="📦 Generate Packing List PDF", command=generate_packing_list_pdf, bg="#16a085", fg="white", width=26).pack(side="left", padx=6)
tk.Button(action_frame,text="📄 Export Unmatched Rows", command=export_unmatched_rows, bg="#f39c12", fg="white", width=22).pack(side="left", padx=6)
tk.Checkbutton(action_frame,text="Open PDF after Export",variable=pdf_open_var,bg="#f0f4f8",font=("Segoe UI",10)).pack(side="left",padx=12)

# Layout selection
layout_frame = tk.LabelFrame(root,text="Step 2: Choose Label Layout",padx=12,pady=12,font=("Segoe UI",11,"bold"))
layout_frame.pack(fill="x", padx=15, pady=8)
for l in ["21 Label","2 Label","12 Label"]:
    tk.Radiobutton(layout_frame,text=l,variable=label_layout_var,value=l,font=("Segoe UI",10)).pack(side="left",padx=12)

# Card Number range
range_frame = tk.LabelFrame(root,text="Optional: Card Number Range Filter",padx=12,pady=12,font=("Segoe UI",11,"bold"))
range_frame.pack(fill="x", padx=15, pady=8)
tk.Label(range_frame,text="Start Card Number:",font=("Segoe UI",10)).pack(side="left", padx=6)
tk.Entry(range_frame,textvariable=start_card_var,width=20,font=("Segoe UI",10)).pack(side="left", padx=6)
tk.Label(range_frame,text="End Card Number:",font=("Segoe UI",10)).pack(side="left", padx=6)
tk.Entry(range_frame,textvariable=end_card_var,width=20,font=("Segoe UI",10)).pack(side="left", padx=6)

# Treeview
tree_frame = tk.LabelFrame(root,text="Generated Data Preview",padx=8,pady=8,font=("Segoe UI",11,"bold"))
tree_frame.pack(fill="both",expand=True,padx=15,pady=8)
tree_scroll_y = tk.Scrollbar(tree_frame,orient="vertical"); tree_scroll_y.pack(side="right",fill="y")
tree_scroll_x = tk.Scrollbar(tree_frame,orient="horizontal"); tree_scroll_x.pack(side="bottom",fill="x")
tree = ttk.Treeview(tree_frame,yscrollcommand=tree_scroll_y.set,xscrollcommand=tree_scroll_x.set); tree.pack(fill="both",expand=True)
tree_scroll_y.config(command=tree.yview); tree_scroll_x.config(command=tree.xview)

root.mainloop()