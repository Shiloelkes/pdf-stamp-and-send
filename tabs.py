#tabs.py
from tkinter import *
from tkinter import filedialog, messagebox
import pandas as pd
from tkinter import ttk
import os
import sys

recipients_result = None
optional_fields_names=set()
IGNORE_OPTION = "Ignore"

DEFAULT_REQUIRED_FIELDS = [
    "Name",
    "Phone Number",
    "Email"
]

DEFAULT_OPTIONAL_FIELDS = [
    "Last Name",
    "Address",
    "Details",
    "Skip"
]

FIELD_ALIASES = {
    "Name": [
        "full name",
        "שם",
        "שם מלא",
        "given name",
        "שם פרטי",
        "First Name"
    ],
    "Last Name": [
        "surname",
        "family name",
        "שם משפחה",
        "family",
        "משפחה"
    ],
    "Phone Number": [
        "phone",
        "mobile",
        "cellphone",
        "טלפון",
        "מספר טלפון",
        "מס' פלאפון",
        "נייד",
        "פלאפון",
        "מספר פלאפון",
    ],
    "Email": [
        "email address",
        "e-mail",
        "mail",
        "מייל",
        "דואר אלקטרוני"
    ],
    "Address": [
        "מגורים",
        "כתובת"
    ],
    "Details": [
        "notes",
        "פרטים",
        "הערות"
    ],
    "Skip": [
        "done",
        "דלג"
    ]
}

def printb():
    if df is None:
        msg_label.config(text="choose file before",fg="red")
        return
    if len(submit_dict):
        try:
            first_row = df.iloc[0]

            mapped_row = {}

            for field, excel_column in submit_dict.items():
                mapped_row[field] = first_row[excel_column]

            print(mapped_row)
            for i in range(len(df)):
                print(f"----Recipient {i+1}----")
                for keys in submit_dict:
                    print(f"{keys}: " , df.loc[df.index[i],submit_dict.get(keys)])
            msg_label.config(text="ההדפסה הצליחה")
        except Exception as e:
            print(f"failed to print {e}")
            return
    else:
        msg_label.config(text="set all the fields and submit",fg="green")
        messagebox.showerror(title='ERROR!', message="please set all fields before you can print")
        print("יש להגדיר את כל התאים")


def submit():
    check_set=set()
    times_ignore=0
    for label,value in combo_boxes.items():
        if value.get() == IGNORE_OPTION:
            times_ignore=times_ignore+1
            continue
        if value.get()=="":
            print("hey you forgot to set "+label)
            msg_label.config(text=f"set {label}",fg="red")
            messagebox.showerror(title='ERROR!',message="please set "+label)
            return
        check_set.add(value.get())
    if (len(check_set)+times_ignore)!=len(combo_boxes):
        print("בחרת עמודה יותר מפעם אחת")
        msg_label.config(text="בחרת עמודה יותר מפעם אחת",fg="yellow",bg="black")
        if messagebox.askyesno(title='ask yes or no',message='בחרת עמודה יותר מפעם אחת, בכוונה?'):
            print('מעולה, בוא נמשיך')
            # msg_label.config(text='מעולה, בוא נמשיך', bg="white")
        else:
            msg_label.config(text="המשך להגדיר",fg="black",bg="red")
            return
    for label, value in combo_boxes.items():
        if value.get() == IGNORE_OPTION:
            continue
        submit_dict[label] = value.get()
    print('הכל הוגדר')
    msg_label.config(text="הכל הוגדר!!\u200F",fg="green",bg="white")

def end_scope(window, message,exit_msg=None,title="Error"):
    messagebox.showerror(title, message)
    window.destroy()
    sys.exit(exit_msg)

def build_recipients():
    if df is None:
        msg_label.config(text="יש לבחור קובץ", fg="red")
        return None

    if df.empty:
        msg_label.config(text="קובץ ה־Excel ריק", fg="red")
        return None

    if not submit_dict:
        msg_label.config(
            text="יש ללחוץ תחילה על Submit",
            fg="red"
        )
        return None

    if mapping_changed():
        msg_label.config(
            text="העמודות השתנו — יש ללחוץ שוב על Submit",
            fg="red"
        )
        return None
    final_list=[]
    try:
        for i in range(len(df)):
            recipient={}
            for keys in submit_dict:
                recipient[keys]=df.loc[
                    df.index[i],
                    submit_dict.get(keys)]
            final_list.append(recipient)
        msg_label.config(text="confirm",fg="green")
        return final_list
    except Exception as e:
        msg_label.config(text=str(e),fg="red")
        return None

def confirm_recipients():
    global recipients_result

    recipients = build_recipients()

    if recipients is None:
        return

    recipients_result = recipients
    window.destroy()

def normalize(text):
    return "".join(str(text).split()).casefold()

def openFile():
    global values
    global df
    filepath=filedialog.askopenfilename(initialdir=os.path.dirname(__file__),
                                        title="choose file to open",
                                        filetypes=(("Excel files", ("*.xlsx","*.xlsm")),)
                                        )
    if not filepath:
        return

    try:
        df = pd.read_excel(filepath)
    except Exception as e:
        msg_label.config(text=f" שגיאה בקריאת הקובץ: {e}")
        return
    values=list(df.columns)
    normalized_values = {
        normalize(value): value
        for value in values
    }
    for label,combo in combo_boxes.items():
        if label in optional_fields_names:
            combo_values=[IGNORE_OPTION]+values
        else:
            combo_values=values
        combo.configure(values=combo_values)
        if combo.get() not in (values):
            combo.set("")
        aliases = [label] + FIELD_ALIASES.get(label, [])
        for alias in aliases:
            normalized_alias=normalize(alias)

            if normalized_alias in normalized_values:
                combo.set(normalized_values[normalized_alias])
                break

    submit_dict.clear()
    msg_label.config(text="הגדר עמודות",fg="black")

def mapping_changed():
    for label, value in combo_boxes.items():
        if value.get() == IGNORE_OPTION:
            if label in submit_dict:
                return True
            continue
        if submit_dict.get(label) != value.get():
            return True

    return False


def open_recipients_mapper(
    parent=None,
    required_fields=None,
    optional_fields=None
):
    global window
    global values
    global df
    global combo_boxes
    global submit_dict
    global recipients_result
    global msg_label

    if required_fields is None:
        required_fields = DEFAULT_REQUIRED_FIELDS.copy()

    if optional_fields is None:
        optional_fields = DEFAULT_OPTIONAL_FIELDS.copy()

    fields = required_fields + optional_fields

    global optional_fields_names
    optional_fields_names=set(optional_fields)

    values = []
    df = None
    combo_boxes = {}
    submit_dict = {}
    recipients_result = None

    if parent is None:
        window = Tk()
    else:
        window = Toplevel(parent)
        window.grab_set()

    window.geometry("300x450")

    window.columnconfigure(0, weight=1)
    window.columnconfigure(1, weight=1)
    window.columnconfigure(2, weight=1)


    for row,label in enumerate (fields):
        Label(window,text=label).grid(
            row=row+1,column=0,padx=5,pady=5,sticky="w"
        )
        combo=ttk.Combobox(window,
                             values = values,
                             state="readonly",
                              )
        combo.grid(row=row+1, column=1, padx=5, pady=5)
        combo_boxes[label]=combo

    open_button = Button(window,text="open", command=openFile)
    open_button.grid(row=0, column=0, padx=5, pady=5, sticky="w")
    submit_button=Button(window,text="submit",command=submit)
    submit_button.grid(row=len(fields)+1,column=1,pady=10)
    print_button=Button(window,text="print",command=printb)
    print_button.grid(row=len(fields)+1,column=2,padx=10)
    msg_label=Label(window,text="choose file",bg="white",wraplength=200,font=("Arial",25))
    msg_label.grid(row=len(fields)+3,column=0, columnspan=3,pady=10)
    confirm_button = Button(window,text="confirm", command=confirm_recipients)
    confirm_button.grid(row=len(fields)+5,column=0,columnspan=3)


    if parent is None:
        window.mainloop()
    else:
        parent.wait_window(window)

    return recipients_result

if __name__ == "__main__":
    recipients = open_recipients_mapper()
    print(recipients)