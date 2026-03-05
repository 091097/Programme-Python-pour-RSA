import DIVERSES_FONCTIONS
from docx.shared import Cm
import os

def programme_de_lancement (reactions_a_imprimer, coef, num_vue=1) :
    # Connexion au modèle Robot ouvert par l'utilisateur
    modele_robot = DIVERSES_FONCTIONS.connexion_au_modele_robot()
    
    documentWord = DIVERSES_FONCTIONS.parametrage_document_word ()

    # Création de la vue de la strucure
    documentWord.add_heading('Vue de la structure', 1)
    documentWord.add_paragraph("Entraxe :", 'List Bullet')
    documentWord.add_paragraph("Continuité :", 'List Bullet')
    chemin_image = DIVERSES_FONCTIONS.vue_de_la_structure(num_vue)
    for i in range (0,len(chemin_image)) :
        documentWord.add_picture(chemin_image[i], width=Cm(17))
        documentWord.add_paragraph("", 'Normal')
        documentWord.add_paragraph("", 'Normal')
        os.remove(chemin_image[i])



    # Tableau de données des noeuds
    documentWord.add_heading('Données - Noeuds', 1)
    tableau_des_noeuds = documentWord.add_table(1, 6, 'Table Grid')
    nom_entete_noeuds = ["Noeud", "X[m]", "Y[m]", "Z[m]", "Code de l'appui", "Appui"]
        # Remplissage de l'entête
    DIVERSES_FONCTIONS.remplissage_de_l_entete (tableau_des_noeuds, nom_entete_noeuds)

            # Remplissage du tableau
    noeuds = DIVERSES_FONCTIONS.tableau_des_noeuds()
    for i in range(0,len(noeuds)) :
        ligne = tableau_des_noeuds.add_row().cells
        for j in range(0,len(nom_entete_noeuds)) :
            ligne[j].text = str(noeuds[i][nom_entete_noeuds[j]])

    print("\n","\n")

    # Tableau de données des cas de charges
    documentWord.add_heading('Chargements - Cas', 1)
    tableau_des_cas_de_charges = documentWord.add_table(1, 4, 'Table Grid')
    nom_entete_cas_de_charges = ["Cas", "Nom du cas", "Nature", "Type d'analyse"]
        # Remplissage de l'entête
    DIVERSES_FONCTIONS.remplissage_de_l_entete (tableau_des_cas_de_charges, nom_entete_cas_de_charges)

        # Remplissage du tableau
    cas_de_charges = DIVERSES_FONCTIONS.tableau_des_cas_de_charges()
    for i in range(0,len(cas_de_charges)) :
        ligne = tableau_des_cas_de_charges.add_row().cells
        for j in range(0,len(nom_entete_cas_de_charges)) :
            ligne[j].text = str(cas_de_charges[i][nom_entete_cas_de_charges[j]])

    print("\n","\n")


    # Tableau de données des noeuds et cas de charges

    # Programme pour constituer l'entête du tableau des réactions
    documentWord.add_heading('Réactions - Valeurs', 1)
    nom_entete_cas_de_charges = ["Noeud/Cas", "Nom du cas"]
    nom_entete_cas_de_charges[1:1] = reactions_a_imprimer
    tableau_des_noeuds_et_cas_de_charges = documentWord.add_table(1, len(nom_entete_cas_de_charges), 'Table Grid')


        # Remplissage de l'entête
    DIVERSES_FONCTIONS.remplissage_de_l_entete (tableau_des_noeuds_et_cas_de_charges, nom_entete_cas_de_charges)

        # Remplissage du tableau. Ici, on décompose le dictionnaire des réactions dans un tableau en fonction des réactions choisies par l'utilisateur.
    noeuds_et_cas_de_charges = DIVERSES_FONCTIONS.tableau_des_reactions(coef)
    for i in range(0,len(noeuds_et_cas_de_charges)-1) :
        ligne = tableau_des_noeuds_et_cas_de_charges.add_row().cells
        try :
            ligne[0].text = str(noeuds_et_cas_de_charges[i]["Noeud"]) + "/   " + str(noeuds_et_cas_de_charges[i]["Cas"])

        except KeyError :
            ligne[0].text = ""

        for j in range(0,len(reactions_a_imprimer)) :
            try :
                ligne[j+1].text = str(noeuds_et_cas_de_charges[i][reactions_a_imprimer[j]])
            except KeyError :
                ligne[j+1].text = ""
        try :
            ligne[j+2].text = str(noeuds_et_cas_de_charges[i]["Nom du cas"])
        except KeyError :
            ligne[j+2].text = ""
    
    return documentWord

