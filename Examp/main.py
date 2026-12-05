import tkinter as tk
from tkinter import ttk, filedialog
import customtkinter as ctk
from PIL import Image



next_icon = ctk.CTkImage(
    light_image=Image.open("icon/next_light.png"),
    dark_image=Image.open("icon/next_dark.png"),  # Jasna ikona do ciemnego motywu
    size=(20, 20)                               # Dokładny rozmiar ikony w pikselach
)

docx_icon = ctk.CTkImage(
    light_image=Image.open("icon/file_light.png"),
    dark_image=Image.open("icon/file_dark.png"),  # Jasna ikona do ciemnego motywu
    size=(20, 20)                               # Dokładny rozmiar ikony w pikselach
)
help_icon = ctk.CTkImage(
    light_image=Image.open("icon/help_light.png"),
    dark_image=Image.open("icon/help_dark.png"),  # Jasna ikona do ciemnego motywu
    size=(20, 20)                               # Dokładny rozmiar ikony w pikselach
)

class App(tk.Tk):
   def __init__(self):
        super().__init__()
        self.title('GUI Prototype')
        self.geometry("900x650")
        self.minsize(800, 650)

        Header(self)
        Container(self)

        self.configure(menu = Menu())
        self.mainloop()


class Menu(tk.Menu):
    def __init__(self):
        super().__init__()
        file = tk.Menu()
        self.add_cascade(label = 'file', menu = file)
        file.add_cascade(label = 'Open',menu =  tk.Button())

class Header(ttk.LabelFrame):
    def __init__(self, parent):
        super().__init__(parent, relief='solid', borderwidth=1)

    
        
        con = ctk.CTkFrame(self)
        con.pack(expand=True, fill='x')
        ctk.CTkButton(con, 
            text='',
            image=help_icon,
            command= self.help_open,
            corner_radius=30,
            width=30,
            height=30,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),).pack(side='right', pady='5',padx=('3','50')) 
        ctk.CTkButton(con, 
            text='',
            image=docx_icon,
            corner_radius=30,
            width=30,
            height=30,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),).pack(side='right', pady='5',padx='3')
        ctk.CTkButton(con, 
            state='disabled',
            text='',
            image=next_icon,
            corner_radius=40,
            width=20,
            height=20,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),).pack(side='right', pady='5',padx='3')
           
    

        self.pack(fill='x',pady=20)

    def help_open(self):
       
        # 1. Tworzysz nowe okno potomne
        okno = ctk.CTkToplevel(self)
        okno.title("Nowe okno")
        okno.geometry("400x300")
        
        # 2. Wrzucasz do niego zawartość
        ctk.CTkLabel(okno, text="To jest nowe okno!").pack(pady=40)
        ctk.CTkButton(okno, text="Zamknij", command=okno.destroy).pack(pady=10)
        
        # 3. Wymuszasz, aby wyskoczyło na wierzch (ważne na macOS)
        okno.lift()
        okno.focus_force()

class Container(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, borderwidth=1)
        self.columnconfigure(0, weight = 1,)
        self.columnconfigure(1, weight = 2,)
        self.rowconfigure(0, weight = 1,)
        ctk.CTkLabel(self, text='Brak Pytań',fg_color=('#f5f5f5','#2f2f2f')).grid(row = 0, column = 0, sticky = 'nesw')
        
        ctkf = ctk.CTkFrame(self,fg_color='transparent')
        ctkf.grid(row = 0, column = 1, sticky = 'nesw', padx=40, pady=40)
        tk.Text(ctkf,borderwidth=0.5,font=('Arial',18,'normal'),width=40,height=13).pack(expand=True, fill='both')
        ctk.CTkButton(ctkf, 
            state='disabled',
            text='Przejdź dalej',
            cursor="notallowed",
            image=next_icon,
            corner_radius=60,
            width=60,
            height=60,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),).pack( pady='5',padx='3',expand=True,)
        #self.bind_all('<MouseWheel>', lambda event: print(event))



        self.pack(expand=True, fill='both', padx=13, pady=10)


App()  