# Ce programme a pour objectif d'importer des résultats depuis le logiciel Robot Structural Analysis vers un fichier word qui sera mise en page pour un usage professionnel.
from win32com.client import constants
import win32com.client
from docx import Document
from docx.shared import Cm
from docx.shared import Pt, RGBColor
import os
import time


# Fonction pour se connecter au modèle Robot ouvert par l'utilisateur
def connexion_au_modele_robot():

    logiciel_RSA = win32com.client.dynamic.Dispatch("Robot.Application")
    # logiciel_RSA = win32com.client.GetActiveObject("Robot.Application")
    fichier_RSA = logiciel_RSA.Project
    modele = fichier_RSA.Structure

    return modele, fichier_RSA


# Traitement et rangement dans un tableau

        # Fonction pour récuperer le code d'un appui

def recuperer_le_code_d_un_appui (appui) :
    code=""
    code += "b" if appui.GetLabel(0).Data.UX == -1 else "l"
    code += "b" if appui.GetLabel(0).Data.UY == -1 else "l"
    code += "b" if appui.GetLabel(0).Data.UZ == -1 else "l"
    code += "b" if appui.GetLabel(0).Data.RX == -1 else "l"
    code += "b" if appui.GetLabel(0).Data.RY == -1 else "l"
    code += "b" if appui.GetLabel(0).Data.RZ == -1 else "l"

    return code

        # Fonction pour récupérer les noeuds qui ont des appuis

def tableau_des_noeuds () :
    # donnees_noeud = {}
    tableau_noeuds=[]
    modele_actuel, fichier = connexion_au_modele_robot()
    serveur_des_noeuds = modele_actuel.Nodes
    tous_les_noeuds=serveur_des_noeuds.GetAll()
    for i in range (1,tous_les_noeuds.Count+1) :
        noeud = tous_les_noeuds.Get(i)
        if noeud.HasLabel(0) :
            donnees_noeud = {}
            donnees_noeud["Noeud"]=noeud.Number
            donnees_noeud["X[m]"]=round(noeud.X,2)
            donnees_noeud["Y[m]"]=round(noeud.Y,2)
            donnees_noeud["Z[m]"]=round(noeud.Z,2)
            donnees_noeud["Code de l'appui"]=recuperer_le_code_d_un_appui(noeud)
            donnees_noeud["Appui"]=noeud.GetLabelName(0)
            tableau_noeuds.append(donnees_noeud)

    return tableau_noeuds


        # Fonction pour recupérer les cas de charges



def tableau_des_cas_de_charges () :
    nature_des_cas_de_charge =[(0,"Structurelle"),(1,"Catégorie A"),(2,"Vent"),(3,"Neige"),(5,"Neige accidentelle"),(6,"Sismique"), (-1, " ")]
    type_d_analyse_des_cas_de_charge =[(1,"Statique linéaire"), (2,"Statique non linéaire"), (11, "Modale"), (13, "Dynamique sismique"), (12, "Spectral"), (30, "Roulant")]
    tableau_cas=[]
    modele_actuel, fichier = connexion_au_modele_robot()
    serveur_des_cas_de_charge = modele_actuel.Cases
    tous_les_cas_de_charge=serveur_des_cas_de_charge.GetAll()
    for i in range (1,tous_les_cas_de_charge.Count+1) :
        cas_de_charge = tous_les_cas_de_charge.Get(i)

        if cas_de_charge.Type == 0 :
            donnees_cas_de_charge = {}
            donnees_cas_de_charge["Cas"]=cas_de_charge.Number
            donnees_cas_de_charge["Nom du cas"]=cas_de_charge.Name
            for nature in nature_des_cas_de_charge : 
                if nature[0]==cas_de_charge.Nature : 
                    donnees_cas_de_charge["Nature"]=nature[1]
            for typedecharge in type_d_analyse_des_cas_de_charge : 
                if typedecharge[0]==cas_de_charge.AnalizeType : 
                    donnees_cas_de_charge["Type d'analyse"]=typedecharge[1]
            tableau_cas.append(donnees_cas_de_charge)

    return  tableau_cas


# tableau_des_cas_de_charges()  

        # Fonction pour recupérer les reactions

def tableau_des_reactions (coef_reactions) :
    modele_actuel, fichier = connexion_au_modele_robot()
    tableau_reaction=[]
    numero_du_noeud=[]
    numero_des_cas_de_charge=[]
    tableau_de_tous_les_noeuds = tableau_des_noeuds()
    for noeud in tableau_de_tous_les_noeuds :
        numero_du_noeud.append(noeud["Noeud"])
    tableau_de_tous_les_cas_de_charge = tableau_des_cas_de_charges()
    for cas in tableau_de_tous_les_cas_de_charge :
        numero_des_cas_de_charge.append(cas["Cas"])
    for num_noeud in numero_du_noeud :
        i=0 # Pour indiquer le cas de charge
        for num_cas in numero_des_cas_de_charge :
            donnees_reaction = {}
            donnees_reaction["Noeud"] = num_noeud
            donnees_reaction["Cas"] = num_cas
            Reactions = modele_actuel.Results.Nodes.Reactions.DDC(num_noeud,num_cas)
            donnees_reaction["FX [daN]"] = round(((Reactions.FX)/10)*coef_reactions,0) #Reactions.FX
            donnees_reaction["FY [daN]"] = round(((Reactions.FY)/10)*coef_reactions,0) #Reactions.FY
            donnees_reaction["FZ [daN]"] = round(((Reactions.FZ)/10)*coef_reactions,0) #Reactions.FZ
            donnees_reaction["MX [daN.m]"] = round(((Reactions.MX)/10)*coef_reactions,0) #Reactions.MX
            donnees_reaction["MY [daN.m]"] = round(((Reactions.MY)/10)*coef_reactions,0) #Reactions.MY
            donnees_reaction["MZ [daN.m]"] = round(((Reactions.MZ)/10)*coef_reactions,0) #Reactions.MZ
            donnees_reaction["Nom du cas"] = tableau_de_tous_les_cas_de_charge[i]["Nom du cas"]
            i=i+1
            tableau_reaction.append(donnees_reaction) 
        tableau_reaction.append({}) 


    return tableau_reaction



        # Fonction pour créer une vue de la structure


def vue_de_la_structure (num_vue=1) :
    chemin_image = []
    modele_actuel, fichier = connexion_au_modele_robot()
    vue_modele_actuel = fichier.ViewMngr

    # vue_01=vue_modele_actuel.GetView(num_vue)
    nombre_vues = vue_modele_actuel.ViewCount

    for i in range (2,nombre_vues+1) :
        vue = vue_modele_actuel.GetView(i)
        nom_capture = "vue " + str(i) + ".jpeg"
        chemin_image.append (os.path.join(os.getcwd(), nom_capture)) # Faire une capture de la vue et la sauveagrde comme un fichier temporaire
        vue_finale_structure = vue.Printable.SaveToFile(chemin_image[i-2], 5)
        
        time.sleep(1) # Attendre 1 seconde pour que la capture soit prise
    # vue_modele_actuel.RecycleViews = True

    
    return chemin_image


# vue_de_la_structure()



        # Paramètrage du document Word


def parametrage_document_word () :
     
    modele_actuel, fichier_RSA = connexion_au_modele_robot()

    document = Document()
    feuilles = document.sections[0]
    # Définition du format du document
    feuilles.page_width = Cm(21) 
    feuilles.page_height = Cm(29.7)
    # Définition des marges
    feuilles.top_margin = Cm(1.27)
    feuilles.bottom_margin = Cm(1.27)
    feuilles.left_margin = Cm(1.7)
    feuilles.right_margin = Cm(1.27)
    # Formatage des titres 
        # Titre 1
    titre1 = document.styles['Heading 1'].font
    titre1.name = 'Trebuchet MS'
    titre1.size = Pt(16)
    titre1.bold = True
    titre1.color.rgb = RGBColor(31, 73, 125)
    titre1.alignment = 0
        # Titre 2
    titre2 = document.styles['Heading 2'].font
    titre2.name = 'Trebuchet MS'
    titre2.size = Pt(14)
    titre2.bold = True
    titre2.color.rgb = RGBColor(31, 73, 125)
    titre2.alignment = 0
        # Titre 3
    titre3 = document.styles['Heading 3'].font
    titre3.name = 'Trebuchet MS'
    titre3.size = Pt(12)
    titre3.bold = True
    titre3.color.rgb = RGBColor(31, 73, 125)
    titre3.alignment = 0
        # Style normal
    style_normal = document.styles['Normal'].font
    style_normal.name = 'Times New Roman'
    style_normal.size = Pt(11)
    style_normal.color.rgb = RGBColor(0, 0, 0)
    style_normal.alignment = 0

        # Formatage de l'entête
    chemin_fichier = fichier_RSA.FileName
    nom_du_fichier = os.path.basename(chemin_fichier)
    entete = feuilles.header
    entete.paragraphs[0].text = "DESCENTE DE CHARGES    -   " + nom_du_fichier + "\n"
    entete.paragraphs[0].alignment = 0

    return   document


        # Remplissage de l'entête des tableaux

def remplissage_de_l_entete (tableau, nom_entete_colonne) :
    tableau.autofit = False
    for i, cell in enumerate(nom_entete_colonne):
        run = tableau.rows[0].cells[i].paragraphs[0].add_run(cell)
        run.bold = True
    """
    for j, col in enumerate(tableau.columns):
        mot_le_plus_long = 0 
        for row in tableau.rows:
            texte_cellule =  row.cells[j].text
            if len(texte_cellule) > mot_le_plus_long:
                mot_le_plus_long = len(texte_cellule)
    col.width = Cm(0.01*(mot_le_plus_long))
    """
    return


        # Fonction pour récupérer un nombre numérique

def recuperation_d_un_nombre_entier (message) :
    try:
        nbr = int(message)
    except :
        print("Veuillez saisir un nombre entier")
        return recuperation_d_un_nombre_entier(message)
    return message