# MINI PROJECT -1
# Tasmiya Fathima Shabeer Ahmed - 64240035
# Resources:
#   https://docs.python.org/3/library/dialog.html

from tkinter import *
from tkinter import filedialog, messagebox, ttk, Listbox
from openpyxl import load_workbook, Workbook
import random
import json

class HealthyLifestyle:
    def __init__(self,root):

        self.root = root
        root.title("Healthy Lifestyle Planner")  
        root.geometry("500x600+400+30")

        root.columnconfigure(0, weight=1)            # doing it manually coz for row 3 and 7 i had to change the weights
        root.columnconfigure(1, weight=1)
        root.rowconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)
        root.rowconfigure(3, weight=2)
        root.rowconfigure(4, weight=1)
        root.rowconfigure(5, weight=1)
        root.rowconfigure(6, weight=1)
        root.rowconfigure(7, weight=2)
        root.rowconfigure(8, weight=1)
        root.rowconfigure(9, weight=1)
        
        ttk.Button(root, text= "import excel file", command= self.import_excel_file).grid(row=0, columnspan=2)

        self.combobox_value = StringVar(value="Sports")
        self.combobox = ttk.Combobox(root, textvariable=self.combobox_value, values= ["Sports", "Food Plans", "Activities"], state= "readonly", width= 15)
        self.combobox.grid(row=1, column=0, pady=5) 

        self.listbox = Listbox(root)
        self.listbox.grid(row=3, column= 0)

        self.combobox.bind("<<ComboboxSelected>>", self.update_list)

        self.selected_listbox = Listbox(root)
        self.selected_listbox.grid(row=3, column= 1)

        self.add = ttk.Button(root, text= "Add", width=10, command= self.add_items)
        self.add.grid(row=4, column=0)

        self.delete = ttk.Button(root, text= "Delete", width=10, command= self.delete_items)
        self.delete.grid(row=5, column=0)

        self.randomize = ttk.Button(root, text="Randomize", width=10, command= self.randomize_items)
        self.randomize.grid(row=6, column=0)

        self.text_widget = Text(root, height=15, width=60)
        self.text_widget.grid(row=7, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

        self.week_label = Label(root, text="Week Number:")
        self.week_label.grid(row=8, column=0)

        self.week_entry = Entry(root)
        self.week_entry.grid(row=8, column=1)
        
        self.filetype_var = StringVar(value="txt")
        self.filetype_combobox = ttk.Combobox(root, textvariable=self.filetype_var, values=["txt", "xlsx", "json"], state="readonly", width=5)
        self.filetype_combobox.grid(row=9, column=0, sticky="ew", padx=30)

        self.export_btn = ttk.Button(root, text="Export", width=10, command=self.export_data)
        self.export_btn.grid(row=9, column=1, padx=10, pady=5)
        
        self.sports = []
        self.food = []
        self.activities = []
        self.selected_items = {"Sports": [], "Food Plans": [], "Activities": []}

# func to import the excel file using openpyxl
    def import_excel_file(self):
        filepath = filedialog.askopenfilename(title="Select Excel File",filetypes=[("Excel Files", "*.xlsx")])   #https://docs.python.org/3/library/dialog.html 
        if not filepath:
            return             #incase the user decides to cancel selection
        
        try:
            workbook = load_workbook(filepath)         #obviously cant load the excel files from tkinter so i'm using the excel method taught(more like self taught)
            sheet = workbook.active

            self.sports = [str(cell.value).strip() for cell in sheet["A"] if cell.value]   # since only 3 colomns im manually doin it 
            self.food = [str(cell.value).strip() for cell in sheet["B"] if cell.value]
            self.activities = [str(cell.value).strip() for cell in sheet["C"] if cell.value]

            messagebox.showinfo("Sucess!", "data imported successfully!") # success and error messgaes 
            self.update_list()

        except Exception as e:
            messagebox.showerror("error!", f"failed to import file \n error: {str(e)}")

#func to update the list and add elements from the excel file into it
    def update_list(self, event= None):
        self.listbox.delete(0, END)

        category = self.combobox_value.get()

        self.selected_listbox.delete(0, END)
        self.selected_items[category] = []  # Reset stored selections
        
        self.items = []    

        if category == "Sports":         # for each category just save evrything into the list
            items = self.sports
        elif category == "Food Plans":
            items = self.food
        else:
            items = self.activities
        
        for item in items:
            self.listbox.insert(END, item)

#func to add items to the "selected list"
    def add_items(self):
        category1 = self.combobox_value.get()
        selected_indexes_add = self.listbox.curselection()    #getting the index

        if not selected_indexes_add:
            messagebox.showwarning("warning", "select an item frist")
            return

        if len(self.selected_items[category1])>=7:             # the no. of items should not exceed 
            messagebox.showerror("Error", "Maximum 7 items allowed per category")
            return
        
        selected_item = self.listbox.get(selected_indexes_add[0])    #using that index 
    
        if selected_item not in self.selected_listbox.get(0, END):
            self.selected_listbox.insert(END, selected_item)
            self.selected_items[category1].append(selected_item)
    
        self.listbox.selection_clear(0, END)

        self.update_text_widget()

#func to delete utems from the selected list
    def delete_items(self):
        category2 = self.combobox_value.get()
        selected_indexes_del = self.selected_listbox.curselection()

        if not selected_indexes_del:
            messagebox.showerror("Warningg", "select an item to deletee!")

        del_item = self.selected_listbox.get(selected_indexes_del[0])  #getting the item to delete 
        self.selected_listbox.delete(selected_indexes_del[0])      #deleting from listbox

        if del_item in self.selected_items[category2]:              #actually deleting it frm the gui too
            self.selected_items[category2].remove(del_item)

        self.update_text_widget()

# fucn to randomly select 7 items from the chosen category
    def randomize_items(self):
        try:
            self.selected_listbox.delete(0, END)   # Clear all current selections
            for category in self.selected_items:
                self.selected_items[category] = []
            
            # Randomize for each category
            categories = {
                "Sports": self.sports,
                "Food Plans": self.food, 
                "Activities": self.activities
            }
            
            for category, items in categories.items():
                if len(items) < 7:
                    messagebox.showerror("Error", 
                                    f"Need at least 7 {category} items to randomize\n"
                                    f"Currently only {len(items)} available")
                    return
                
                random_selection = random.sample(items, 7)    # Select 7 random items
                self.selected_items[category] = random_selection
                
                if category == self.combobox_value.get():     # If this is the currently selected category, update the listbox
                    for item in random_selection:
                        self.selected_listbox.insert(END, item)
            
            self.update_text_widget()
            
        except Exception as e:
            messagebox.showerror("Randomization Error",(str(e)))

#func to update the text widget
    def update_text_widget(self):
        self.text_widget.delete(1.0, END)  # Clear current content
    
        # Add Sports section 
        self.text_widget.insert(END, "Sports:\n")
        for item in self.selected_items["Sports"]:
            self.text_widget.insert(END, f"{item}\n")
    
        # Add Food Plans section 
        self.text_widget.insert(END, "\nFood Plans:\n")
        for item in self.selected_items["Food Plans"]:
            self.text_widget.insert(END, f"{item}\n")
    
        # Add Activities section 
        self.text_widget.insert(END, "\nActivities:\n")
        for item in self.selected_items["Activities"]:
            self.text_widget.insert(END, f"{item}\n")

        # now calling this fucntion at the end of each add, del, and randomize methods

# func to export the data in 3 types ( text, excel, json)
    def export_data(self):
        week_num = self.week_entry.get()
        if not week_num:
            messagebox.showerror("Error", "Please enter a week number")
            return
    
        # Default to txt format
        filename = f"HealthyLifeStyleForWeek{week_num}"

        file_type = self.filetype_combobox.get()
        
        if file_type == "txt":
            try:
                content = self.text_widget.get(1.0, END)
                with open(f"{filename}.txt", 'w') as f:
                    f.write(content)
                messagebox.showinfo("Success", f"File saved as {filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to export file: {str(e)}")
        
        elif file_type == "xlsx":
            text_content = self.text_widget.get("1.0", "end-1c")
            data = self.export_to_json(text_content)
                
            if self.convert_excel(data, f"{filename}.xlsx"):
                messagebox.showinfo("Success", f"Data exported to {filename}.xlsx")
        
        elif file_type == "json":
            text_content = self.text_widget.get("1.0", "end-1c")
    
            data = self.export_to_json(text_content)
                        
            with open(f"{filename}.json", "w") as planner:
                json.dump(data, planner, indent=4)
                        
            messagebox.showinfo("Success", f"Data exported to HealthyLifeStyleForWeek{week_num}.json")

#saving it as an excel file
    def convert_excel(self, data, file_name):
        
        try:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Weekly Plan"
            
            days_of_week = ["Day 1","Day 2","Day 3","Day 4","Day 5","Day 6","Day 7"]

            sheet.cell(row=1, column=1, value="Day")
            for col_num, category in enumerate(data.keys(), 2):
                sheet.cell(row=1, column=col_num, value=category)
            
            for row_num, day in enumerate(days_of_week, 2):
                sheet.cell(row=row_num, column=1, value=day)
                
                for col_num, (category, items) in enumerate(data.items(), 2):
                    
                    sheet.cell(row=row_num, column=col_num, value=items[row_num-2])
            
            workbook.save(file_name)
            return True

        except Exception as error:
            messagebox.showerror("Excel Error", f"Failed to create Excel file: {str(error)}")
            return False

#saving it as a json file
    def export_to_json(self, data):
        json_data = {}
        current_category = None
        l = [j.strip() for j in data.split('\n') if j.strip()]
    
        for i in l:
            if i.endswith(':'):
                current_category = i[:-1].lower() 
                json_data[current_category] = []
            elif current_category:
                json_data[current_category].append(i)
        
        return json_data

if __name__=="__main__":
    root = Tk()
    app = HealthyLifestyle(root)
    root.mainloop()
