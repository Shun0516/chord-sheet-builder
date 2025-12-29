import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import openpyxl


time_list = ["Time Signature",
             "2/4",
             "3/4",
             "4/4",
             "6/8"]

section_list = ["Intro",
                "Verse",
                "Chorus",
                "Bridge",
                "Instrumental",
                "Outro"]

last_section_added = None
song_data = []
new_song_started = True

def load_file_from_excel():
    global last_section_added

    file_path = filedialog.askopenfilename(title="Open Chord Sheet",
                                           filetypes=[("Excel Files",
                                                       "*.xlsx")]
                                                       )
    
    if not file_path:
        return
    
    try:
        wb = openpyxl.load_workbook(file_path)
        ws = wb.active
    except:
        messagebox.showerror("Error",
                             "Failed to open Excel file.")
        return
    
    # clear current song
    for item in treeview.get_children():
        treeview.delete(item)
    song_data.clear()
    last_section_added = None

    # read song info
    song_entry.delete(0, "end")
    song_entry.insert(0, ws["B1"].value or "")

    capo.delete(0, "end")
    capo.insert(0, ws["B2"].value or "")

    time.set(ws["B3"].value or "")

    # insert header into treeview
    insert_header()

    # start reading chords
    row = 5
    current_section = None

    while True:
        cell = ws.cell(row=row, column=1).value

        if cell is None:
            break

        text = str(cell).strip()

        # if it's a section name
        if text in section_list:
            current_section = text
        else:
            # it's a chord line
            chords = text.split(" | ")

            song_data.append({"section": current_section,
                              "chords": chords
                              })
            
            # show section only if cahnged
            if current_section != last_section_added:
                display_section = current_section
                last_section_added = current_section
            else:
                display_section = ""

            treeview.insert("", "end",
                            values=(display_section, text))
            
        row += 1

    messagebox.showinfo("Loaded",
                        "Song loaded successfully.")


def new_song():
    global last_section_added

    confirm = messagebox.askyesno("New Song", "Are you sure yu want to start a new song? All unsaved data will be lost!")

    if confirm:
        #  clear treeview
        for item in treeview.get_children():
            treeview.delete(item)

        # reset tracking variables
        last_section_added = None
        # Clear entries
        song_data.clear()
        song_entry.delete(0, "end")
        capo.delete(0, "end")
        capo.insert(0, "Capo")
        time.current(0)
        section.current(0)
        chord_entry.delete(0, "end")

        

        # Set focus to song title
        song_entry.focus()


def clear_selected():
    selected = treeview.selection()

    if not selected:
        tk.messagebox.showwarning("No selection", "Please Select a line from table to clear.")
        return
    
    item_id = selected[0]
    index = treeview.index(item_id)

    # remove from treeview
    treeview.delete(item_id)

    # remove from data list
    if index < len(song_data):
        song_data.pop(index)

    if index >= 3:
        song_data.pop(index - 3)


def on_tree_select(event):
    selected = treeview.selection()
    if selected:
        item = treeview.item(selected[0])
        selection_val, chords_val = item["values"]

        # populate the section dropdown
        if selection_val:
            section.set(selection_val)
        else:
            section.set(section_list[0]) #default if blank

        chord_entry.delete(0, "end")
        chord_entry.insert(0, chords_val.replace(" | ", " "))


def update_chords():
    selected = treeview.selection()
    if not selected:
        messagebox.showwarning("No selection", "Please select a line to update.")
        return

    # get updated values from entry
    section_val = section.get()
    chord_list = chord_entry.get().strip().split()
    chords_val = " | ".join(chord_list)

    # # determine if selection shpuld be shown or blank
    idx = treeview.index(selected[0])
    # item_index = treeview.index(selected[0])
    # prev_item = treeview.get_children() [item_index-1] if item_index > 0 else None
    # if prev_item:
    #     prev_section = treeview.item(prev_item) ["values"][0]
    #     display_section = "" if section_val == prev_section else section_val
    # else:
    #     display_section = section_val

    if idx > 0:
        prev_section = treeview.item(treeview.get_children()[idx - 1], "values")[0]
    else:
        prev_section = None

    section_display = section_val if section_val != prev_section else ""

        # update the selected row

    # update the song_data 
    data_index = idx - 3

    if data_index < 0 or data_index >= len(song_data):
        return

    song_data[data_index]["section"] = section_val
    song_data[data_index]["chords"] = chord_list #keep as list

    treeview.item(selected[0], values=(section_display, chords_val))


    #     # clear entry for next input
    chord_entry.delete(0, "end")


def insert_header():
    treeview.delete(*treeview.get_children())

    title = song_entry.get()
    capo_val = capo.get()
    time_val = time.get()

    treeview.insert("", "end", values=(title, ""))
    treeview.insert("", "end", values=(f"Capo: {capo_val}", f"Time: {time_val}"))
    treeview.insert("", "end", values=("-------------", "-------------"))
    

def add_chords():
    global last_section_added, chords_data

    title = song_entry.get().strip()

    if title == "" or title == "Song Title":
        messagebox.showwarning("Missing Song Title",
                               "Please enter the Song Title before adding chords.")
        return

    # Get user input
    section_name = section.get()
    raw_input = chord_entry.get().strip()

    if raw_input == "":
        return

    chord_list = raw_input.split()

    if len(song_data) == 0:
        insert_header()

    song_data.append({
        "section": section_name,
        "chords": chord_list})
    
    display_chords = " | ".join(chord_list)

    # Determine what to show in section column
    if section_name == last_section_added:
        section_dsiplay = "" #leave blank
    else:
        section_dsiplay = section_name
        last_section_added = section_name

    # determine if we need to show song title, capo, time (first row)
    # if new_song_started:
    #     title_display = song_entry.get()
    #     capo_display = capo.get()
    #     time_display = time.get()
    #     treeview.insert("", "end", values=(title_display, capo_display,
    #                             time_display, section_dsiplay,
    #                             display_chords))
    #     new_song_started = False
    # else:

#     # insert into treeview
    treeview.insert("", "end", values=(section_dsiplay, display_chords))

    # clear entry for next input
    chord_entry.delete(0, "end")


def toggle_mode():
    if mode_switch.instate(["selected"]):
        style.theme_use("forest-light")
    else:
        style.theme_use("forest-dark")


def export_to_excel():
    title = song_entry.get().strip()
    capo_val = capo_var.get()
    time_val = time_var.get()

    if title == "":
        messagebox.showerror("Missing Title",
                             "Please enter a Song Title before exporting.")
        return

    if len(song_data)  == 0:
        messagebox.showerror("No Data",
                             "There are no chords to export.")
        return
    
    filename = f"{title}.xlsx"

    file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                            filetypes=[("Excel files",
                                                        "*.xlsx")],
                                                        initialfile=f"{song_entry.get()}.xlsx")
    # if user cancels, filepath will be empty
    if not file_path:
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Chord Sheet"

    row = 1

    # Song info
    ws.cell(row=row, column=1, value="Title")
    ws.cell(row=row, column=2, value=title)
    row += 1

    ws.cell(row=row, column=1, value="Capo")
    ws.cell(row=row, column=2, value=capo_val)
    row += 1

    ws.cell(row=row, column=1, value="Time Signature")
    ws.cell(row=row, column=2, value=time_val)
    row += 2 # Blank line

    # Add header info
    # ws["A1"] = "Title"
    # ws["B1"] = title
    # ws["A2"] = "Capo:"
    # ws["B2"] = capo_val
    # ws["A3"] = "Time Signature:"
    # ws["B3"] = time_val

    # # Write chords
    # row = 5
    last_section = None

    for entry in song_data:
        section = entry["section"]
        chords = entry["chords"]

        # Write section only when it changes
        if section != last_section:
            ws.cell(row=row, column=1, value=section)
            row += 1
            last_section = section

        # write chord line
        chord_text = " | ".join(chords)
        ws.cell(row=row, column=1, value=chord_text)
        row += 1

    wb.save(file_path)

    messagebox.showinfo("Export Complete",
                        f"File saved at: \n{file_path}")


root = tk.Tk()
root.title("Chord Sheet Builder")
# root.geometry("900x500")

# load PNG icon
icon = tk.PhotoImage(file="tkinter projects/Music Data/icon.png")
root.iconphoto(True, icon)

style = ttk.Style(root)
root.tk.call("source", "tkinter projects/Music Data/forest-light.tcl")
root.tk.call("source", "tkinter projects/Music Data/forest-dark.tcl")
style.theme_use("forest-dark")


title_label = ttk.Label(root, text="Chord Sheet Builder",
                        font=("Segoe UI", 20, "bold"))
title_label.pack(pady=10)

frame = ttk.Frame(root)
frame.pack()

widgets_frame = ttk.LabelFrame(frame, text="Chord Sheet UI")
widgets_frame.grid(row=0, column=0, padx=20, pady=10)

open_btn = ttk.Button(widgets_frame, text="Load File", command=load_file_from_excel)
open_btn.grid(row=0, column=0, padx=5, pady=5, sticky="ew")

song_entry = ttk.Entry(widgets_frame)
song_entry.insert(0, "Song Title")
song_entry.bind("<FocusIn>", lambda e: song_entry.delete("0", "end"))
song_entry.grid(row=1, column=0, padx=5, pady=(0, 5), sticky="ew")

capo_var = tk.StringVar()
capo = ttk.Spinbox(widgets_frame, from_=1, to=12, textvariable=capo_var)
capo.insert(0, "Capo")
capo.grid(row=2, column=0, padx=5, pady=5, sticky="ew")

time_var = tk.StringVar()
time = ttk.Combobox(widgets_frame, values=time_list, textvariable=time_var)
time.current(0)
time.grid(row=3, column=0, padx=5, pady=5, sticky="ew")

section = ttk.Combobox(widgets_frame, values=section_list,)
section.current(0)
section.grid(row=4, column=0, padx=5, pady=5, sticky="ew")

ttk.Label(widgets_frame, text="Example: G Em C D ").grid(row=5, column=0,
                                                               padx=5,
                                                               pady=5,
                                                               sticky="ew")

chord_entry = ttk.Entry(widgets_frame)
# chord_entry.insert(0, "G | Em | C | D")
# chord_entry.bind("<FocusIn>", lambda e: chord_entry.delete("0", "end"))
chord_entry.grid(row=6, column=0, padx=5, pady=5, sticky="ew")

add_btn = ttk.Button(widgets_frame, text="Add", command=add_chords)
add_btn.grid(row=7, column=0, padx=5, pady=5, sticky="ew")

clear_btn = ttk.Button(widgets_frame, text="Delete Line", command=clear_selected)
clear_btn.grid(row=8, column=0, padx=5, pady=5, sticky="ew")

update_btn = ttk.Button(widgets_frame, text="Update", command=update_chords)
update_btn.grid(row=9, column=0, padx=5, pady=5, sticky="ew")

export_btn = ttk.Button(widgets_frame, text="Export to Excel", command=export_to_excel)
export_btn.grid(row=10, column=0, padx=5, pady=5, sticky="ew")

new_btn = ttk.Button(widgets_frame, text="New Song", command=new_song)
new_btn.grid(row=11, column=0, padx=5, pady=5, sticky="ew")

separator = ttk.Separator(widgets_frame)
separator.grid(row=12, column=0, padx=(20, 10), pady=10, sticky="ew")

mode_switch = ttk.Checkbutton(widgets_frame,
                              text="Mode",
                              style="Switch",
                              command=toggle_mode)
mode_switch.grid(row=13, column=0, padx=5, pady=10, sticky="news")


tree_frame = ttk.Frame(frame)
tree_frame.grid(row=0, column=1, pady=10)

treescroll = ttk.Scrollbar(tree_frame)
treescroll.pack(side="right", fill="y")

treeview = ttk.Treeview(tree_frame,
                        columns=("Section","Chords"),
                        show="headings",
                        yscrollcommand=treescroll.set,
                        height=25)
treeview.bind("<<TreeviewSelect>>", on_tree_select)
treeview.heading("Section", text="Section")
treeview.heading("Chords", text="Chords")
treeview.column("Section", width=120)
treeview.column("Chords", width=400)
treeview.pack(fill="both", expand=True)
treescroll.config(command=treeview.yview)



root.mainloop()