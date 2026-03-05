# Ce programme a pour but de transformer le programme principal en une interface graphique
from tkinter import *
from tkinter import ttk
from tkinter import messagebox, simpledialog
import Fonction_de_lancement
import DIVERSES_FONCTIONS
import os
from tkinter import filedialog
from pathlib import Path



composantes_a_imprimer = []
def choix_reactions_a_imprimer_et_generation_du_document() :

    # Demander à l'utilisateur s'il veut pondérer les réactions ou non
    coef_pondere_reactions = 1
    rep_pondere_reactions = messagebox.askyesno("Ponderer les réactions", "Voulez-vous pondérer les réactions ?")
    if rep_pondere_reactions == True :
        coef_pondere_reactions = simpledialog.askfloat("Coefficient de pondération", "Entrez le coefficient de pondération ?")
        messagebox.showinfo("Coefficient de pondération", "Le coefficient de pondération " + str(coef_pondere_reactions)+ " a bien eté ajouté.")
 
    # Demander à l'utilisateur le numéro de vue qu'il veut intégrer
    # num_vue = simpledialog.askinteger("Numéro de vue", "Entrez le numéro de vue que vous voulez utiliser ?")
    # messagebox.showinfo("Numéro de vue", "Le numéro de vue " + str(num_vue)+ " a bien eté pris en compte.")

    global composantes_a_imprimer
    composantes_a_imprimer = []
    # On récupère l'état de chaque case (True/False)
    choix = {
        "FX [daN]": var_fx.get(), "FY [daN]": var_fy.get(), "FZ [daN]": var_fz.get(),
        "MX [daN.m]": var_mx.get(), "MY [daN.m]": var_my.get(), "MZ [daN.m]": var_mz.get()
    }
    
    # On filtre pour ne garder que ce qui est cochure
    for cle, valeur in choix.items() :
        if valeur == True :
            composantes_a_imprimer.append(cle)
    # On lance le programme
    try :
        ddc_word = Fonction_de_lancement.programme_de_lancement(composantes_a_imprimer, coef_pondere_reactions)
    except IndexError:
        messagebox.showerror("ERREUR", "Veuillez choisir au moins une composante")
    
    # On demande l'emplacement de sauvegarde
    chemin_choisi = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Document Word", "*.docx"), ("Tous les fichiers", "*.*")],
        initialfile="DDC.docx",
        title="Choisir l'emplacement de sauvegarde"
    )
    # On sauvegarde le fichier pu on l'ouvre
    if chemin_choisi :
        try :
            ddc_word.save(chemin_choisi)
            reponse_user = messagebox.askyesno("INFO", "La descente de charges a bien été générée.\nVoulez-vous ouvrir le fichier ?")
            if reponse_user :
                 os.startfile(chemin_choisi)
        except Exception as e :
            messagebox.showerror("ERREUR", "Le fichier n'a pas pu être ouvrir. \nVeuillez choisir un autre emplacement de sauvegarde ou fermer le fichier ouvert.")
    return 

    # Création de la fenêtre principale
fenetre = Tk()
fenetre.configure(background="#fdfafa")
# fenetre.iconbitmap(os.path.join(".", "Logo_Aptetude.ico"))
fenetre.title("Export - Descente de charges")
fenetre.resizable(width=False, height=False)
fenetre.geometry("250x200")
fenetre.attributes("-topmost", True)

    # Création du cadre principal
style_cadre = ttk.Style()
style_cadre.configure("TFrame", background="#fdfafa")
mainframe=ttk.Frame(fenetre, style="TFrame", padding=(1), width=300, height=300)
mainframe.grid(column=0, row=0, sticky="nswe")
mainframe.columnconfigure(0, weight=1)
mainframe.rowconfigure(0, weight=1)


# Création des widgets

    # Création des variables des cases à cocher
var_fx = BooleanVar()
var_fy = BooleanVar()
var_fz = BooleanVar()
var_mx = BooleanVar()    
var_my = BooleanVar()
var_mz = BooleanVar()
    
    # Création des cases à cocher
case_fx = Checkbutton(mainframe, text="FX [daN]", anchor="nw" ,variable=var_fx, background="#fdfafa")
case_fx.grid(column=0, row=1)
case_fy = Checkbutton(mainframe, text="FY [daN]", anchor="nw", variable=var_fy, background="#fdfafa")
case_fy.grid(column=0, row=2)
case_fz = Checkbutton(mainframe, text="FZ [daN]", anchor="nw", variable=var_fz, background="#fdfafa")
case_fz.grid(column=0, row=3)
case_mx = Checkbutton(mainframe, text="MX [daN.m]", anchor="nw", variable=var_mx, background="#fdfafa")
case_mx.grid(column=1, row=1)
case_my = Checkbutton(mainframe, text="MY [daN.m]", anchor="nw", variable=var_my, background="#fdfafa")  
case_my.grid(column=1, row=2)  
case_mz = Checkbutton(mainframe, text="MZ [daN.m]", anchor="nw", variable=var_mz, background="#fdfafa")
case_mz.grid(column=1, row=3)

    #Création du titre de la fenêtre
label_titre = Label(mainframe, text="Réactions à imprimer", font=("Trebuchet MS", 16, "bold", "italic"), anchor="nw", justify='center', background="#fdfafa")
label_titre.grid(column=0, row=0, columnspan=2, sticky=W+E, padx=10, pady=10)

    # Création du bouton de validation

btn_valider = Button(mainframe, text="Valider et Générer le rapport", command=choix_reactions_a_imprimer_et_generation_du_document, anchor="nw", justify='center', background="#95ECDD", foreground="#0c0c0c", font=("Trebuchet MS", 11, "bold"))
btn_valider.grid(column=0, row=4, columnspan=2, padx=10, pady=10)


fenetre.mainloop()




 





 
