from tkinter.constants import GROOVE, RAISED, RIDGE
import cv2
import pyzbar.pyzbar as pyzbar
import time
from datetime import date, datetime
import tkinter as tk 
from tkinter import Frame, ttk, messagebox
from tkinter import *
import openpyxl

def main_application():
    window = tk.Tk()
    window.title('Provera Prisutnosti FTN Cacak')
    window.geometry('900x600') 
                       
    index = tk.StringVar()                                             
    year= tk.StringVar()      
    branch= tk.StringVar()
    sec= tk.StringVar() 
    period= tk.StringVar()

    title = tk.Label(window,text="Provera Prisutnosti FTN Cacak",bd=10,relief=tk.GROOVE,font=("times new roman",40),bg="lavender",fg="black")
    title.pack(side=tk.TOP,fill=tk.X)

    Manage_Frame=Frame(window,bg="lavender")
    Manage_Frame.place(x=0,y=80,width=480,height=530)

    ttk.Label(window, text="Broj indexa",background="lavender", foreground="black",font=("Times New Roman", 15)).place(x=100, y=100)
    entry_index = ttk.Entry(window, textvariable=index, width=15, font=("Times New Roman", 13))
    entry_index.place(x=250, y=100)

    ttk.Label(window, text = "Godina studija",background="lavender", foreground ="black",font = ("Times New Roman", 15)).place(x=100,y=150)
    combo_search=ttk.Combobox(window,textvariable=year,width=10,font=("times new roman",13),state='readonly')
    combo_search['values']=('1','2','3','4') 
    combo_search.place(x=250,y=150)

    ttk.Label(window, text = "Smer",background="lavender", foreground ="black",font = ("Times New Roman", 15)).place(x=100,y=200)
    combo_search2=ttk.Combobox(window,textvariable=branch,width=10,font=("times new roman",13),state='readonly')
    combo_search2['values']=("RSI","EE","MEH","IM","IT","SI","ITM","PM","ERI")
    combo_search2.place(x=250,y=200)

    ttk.Label(window, text = "Grupa",background="lavender", foreground ="black",font = ("Times New Roman", 15)).place(x=100,y=250)
    combo_search3=ttk.Combobox(window,textvariable=sec,width=10,font=("times new roman",13),state='readonly')
    combo_search3['values']=('1','2','3')
    combo_search3.place(x=250,y=250)

    ttk.Label(window, text = "Semestar",background="lavender", foreground ="black",font = ("Times New Roman", 15)).place(x=100,y=300)
    combo_search4=ttk.Combobox(window,textvariable=period,width=10,font=("times new roman",13),state='readonly')
    combo_search4['values']=('1','2','3','4','5','6','7','8')
    combo_search4.place(x=250,y=300)

    def checkk():
        if(index.get() and year.get() and branch.get() and period.get() and sec.get()):
            # Zatvori prozor forme i pokreni QR skener
            form_data = {
                'index': index.get(),
                'year': year.get(),
                'branch': branch.get(),
                'sec': sec.get(),
                'period': period.get()
            }
            window.destroy()
            qr_scanner(form_data)
        else:
            messagebox.showwarning("Upozorenje!", "Popunite sva polja!")

    exit_button = tk.Button(window,width=13, text="Prijavi se",font=("Times New Roman", 15),command=checkk,bd=2,relief=RIDGE)
    exit_button.place(x=300,y=380)

    Manag_Frame=Frame(window,bg="lavender")
    Manag_Frame.place(x=480,y=80,width=450,height=530)

    canvas = Canvas(Manag_Frame, width = 300, height = 300,background="lavender")      
    canvas.pack()
    
    # Dodaj try/except za slučaj da slika ne postoji
    try:
        img = PhotoImage(file="ftnlogo.png")      
        canvas.create_image(50,50, anchor=NW, image=img)
    except:
        canvas.create_text(150, 150, text="FTN Logo", font=("Times New Roman", 16))

    window.mainloop()

def qr_scanner(form_data):
    cap = cv2.VideoCapture(0)
    names = []
    today = date.today()
    d = today.strftime("%b-%d-%Y")

    # Otvori fajl u append modu da ne prebrišeš postojeće podatke
    fob = open(d+'.xlsx','a+')
    
    # Ako je fajl prazan, dodaj header
    fob.seek(0)
    if fob.read() == "":
        fob.write("Ime i Prezime"+'\t')
        fob.write("Broj Indeksa" + '\t')
        fob.write("Smer i grupa"+'\t')
        fob.write("Godina"+'\t')
        fob.write("Semestar"+'\t')
        fob.write("Vreme prijave"+'\n')

    def enterData(z):   
        if z in names:
            pass
        else:
            it = datetime.now()
            names.append(z)
            z = ''.join(str(z))
            intime = it.strftime("%H:%M:%S")
            fob.write(z+'\t'+form_data['index']+'\t'+form_data['branch']+'-'+form_data['sec']+'\t'+form_data['year']+'\t'+form_data['period']+'\t'+intime+'\n')
            fob.flush()  # Osiguraj da se podaci odmah zapišu
        return names 
        
    print('Ucitavanje...')

    def checkData(data):
        if data in names:
            print('Vec prisutan')
            return False
        else:
            print('\n'+str(len(names)+1)+'\n'+'Prisutan')
            enterData(data)
            return True

    while True:
        ret, frame = cap.read()
        if not ret:
            break
            
        decodedObjects = pyzbar.decode(frame)
        for obj in decodedObjects:
            if checkData(obj.data):  # Ako je neko nov upisan
                time.sleep(1)
                cap.release()
                cv2.destroyAllWindows()
                fob.close()
                # Vrati se na glavnu formu
                main_application()
                return
           
        cv2.imshow("Frame", frame)

        if cv2.waitKey(1) & 0xFF == ord('g'):
            cv2.destroyAllWindows()
            break
        
    cap.release()
    fob.close()
    # Ako se izađe pritiskom na 'g', vrati se na glavnu formu
    main_application()

# Pokreni aplikaciju
if __name__ == "__main__":
    main_application()