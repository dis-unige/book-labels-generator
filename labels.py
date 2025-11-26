#!/usr/bin/env python
# coding: utf-8

# Script pour générer les étiquettes en LaTeX et le fichier PDF
# Pablo Iriarte / UNIGE - CODIS, avril 2021
# Dernière modification : 30.07.2025
import warnings
warnings.simplefilter(action='ignore', category=FutureWarning)
import subprocess
import sys
import os
import datetime
import shutil
import requests
import string
import io
import pandas as pd
import json
import codecs
import random
import time
from time import sleep
import re

monfichier = sys.argv[1]
monemail = sys.argv[2]
monsite = sys.argv[3]
monlabelparams = sys.argv[4]
params_type = monlabelparams.split('_')[0]
params_discipline = monlabelparams.split('_')[1]
params_format = monlabelparams.split('_')[2]
params_tri = monlabelparams.split('_')[3]
params_verso1 = monlabelparams.split('_')[4]
params_verso2 = monlabelparams.split('_')[5]
params_verso3 = monlabelparams.split('_')[6]
params_verso4 = monlabelparams.split('_')[7]
params_miroir = monlabelparams.split('_')[8]
params_skip = monlabelparams.split('_')[9]
params_decoupedewey2 = monlabelparams.split('_')[10]
params_decoupedewey2n = monlabelparams.split('_')[11]
monfichier_clean = monfichier.split('_;_')[4]
apikey ='XXX'
url_api = 'https://api-eu.hosted.exlibrisgroup.com/almaws/v1/items?item_barcode='
mytimeout = 15

t1 = datetime.datetime.now() 
# log print nom du fichier et time start
print ('Version : 30.07.2025')
print (monfichier + ' | start ' + t1.strftime('%Y-%m-%d %H:%M:%S'))
print ('email : ' + monemail)
print ('site : ' + monsite)
print ('fichier clean : ' + monfichier_clean)
print ('parametre type : ' + params_type)
print ('parametre discipline : ' + params_discipline)
print ('parametre format : ' + params_format)
print ('parametre decoupedewey2 : ' + params_decoupedewey2)
print ('parametre decoupedewey2n : ' + params_decoupedewey2n)
print ('parametre tri : ' + params_tri)
print ('parametre verso1 : ' + params_verso1)
print ('parametre verso2 : ' + params_verso2)
print ('parametre verso3 : ' + params_verso3)
print ('parametre verso4 : ' + params_verso4)
print ('parametre miroir : ' + params_miroir)
print ('parametre skip : ' + params_skip)

# renomage et déplacement des fichiers
myfilein = '/home/www/slsp/outils/uploads/' + monfichier
myfiletemp = '/home/www/slsp/outils/temp/' + monfichier
myfiledone = '/home/www/slsp/outils/labels/done/' + monfichier
myfileresults = '/home/www/slsp/outils/labels/results/' + monfichier + '_tri.xlsx'
myfileproblems = '/home/www/slsp/outils/labels/results/' + monfichier + '_problemes.xlsx'
myfilelatexrecto = '/home/www/slsp/outils/labels/latex/' + monfichier + '_recto.tex'
myfilelatexverso = '/home/www/slsp/outils/labels/latex/' + monfichier + '_verso.tex'
myfiletrash = '/home/www/slsp/outils/trash/' + monfichier

mesresults = ''
mon_erreur = ''

if (monfichier in os.listdir('/home/www/slsp/outils/uploads/')):
    shutil.move(myfilein, myfiletemp)
    # print (os.listdir('/home/www/slsp/outils/uploads/'))
    print ('Fichier déplacé avec succès')

    # lecture des colonnes
    excel_cols = pd.read_excel(myfiletemp, nrows=0)
    cols_ok = 0
    total_lignes = 0
    total_lignes_ok = 0
    total_erreurs = 0

    # ouverture du fichier Excel selon le type d'étiquettes
       
    # Bastions - réetiquetage
    if params_type == 'reetiquetage':
        # test des colonnes
        if ('Code-barre' in excel_cols.columns.values and 'Dewey' in excel_cols.columns.values and 'Cote' in excel_cols.columns.values and '2e cote' in excel_cols.columns.values): 
            cols_ok = 1
            df = pd.read_excel(myfiletemp, usecols=['Code-barre', 'Dewey', 'Cote', '2e cote'], dtype={'Code-barre':str, 'Dewey':str, 'Cote':str, '2e cote':str}, na_filter=False)
        else :
            mon_erreur = 'ERREUR : il manque une des 4 colonnes Code-barre, Dewey, Cote ou 2e cote dans le fichier Excel. Veuillez vérifier votre fichier source, cet erreur est probablement provoqué par l\existance de plusieurs onglets dans le fichier Excel, dans ce cas le script utilise uniquement le premier onglet qui peut ne pas être le bon.'
        
    # Bastions - dewey
    if params_type == 'new':
        # test des colonnes
        if ('Code-barre' in excel_cols.columns.values and 'Dewey' in excel_cols.columns.values and '2e cote' in excel_cols.columns.values): 
            cols_ok = 1
            df = pd.read_excel(myfiletemp, usecols=['Code-barre', 'Dewey', '2e cote'], dtype={'Code-barre':str, 'Dewey':str, '2e cote':str}, na_filter=False)
        else :
            mon_erreur = 'ERREUR : il manque une des 3 colonnes Code-barre, Dewey, ou 2e cote dans le fichier Excel. Veuillez vérifier votre fichier source, cet erreur est probablement provoqué par l\existance de plusieurs onglets dans le fichier Excel, dans ce cas le script utilise uniquement le premier onglet qui peut ne pas être le bon.'
        
    # Bastions - barcodes
    if params_type == 'barcodes':
        # test des colonnes
        if ('Code-barre' in excel_cols.columns.values): 
            cols_ok = 1
            df = pd.read_excel(myfiletemp, usecols=['Code-barre'], dtype={'Code-barre':str}, na_filter=False)
        else :
            mon_erreur = 'ERREUR : il manque la colonne Code-barre dans le fichier Excel. Veuillez vérifier votre fichier source, cet erreur est probablement provoqué par l\existance de plusieurs onglets dans le fichier Excel, dans ce cas le script utilise uniquement le premier onglet qui peut ne pas être le bon.'

    # traitement des données
    if ((cols_ok == 1) and (params_type == 'reetiquetage' or params_type == 'new' or params_type == 'barcodes')):
        # etiquettes à partir d'un fichier excel
        # si onglet : sheet_name='corrigé'
        # colonnes : Code-barre ; Classification Dewey	Cote classification actuelle	2e cote
        # disciplines : all, ang, ara, esp, fra, grm, ita, lat, phi, por, rom, rus, the
        if (params_type == 'new'):
            cotes = pd.read_excel(myfiletemp, usecols=['Code-barre', 'Dewey', '2e cote'],
                  dtype=({'Code-barre' : str, 'Code-barre' : str, 'Dewey' : str, '2e cote' : str}), na_filter=False)
            cotes['DW0'] = cotes['Dewey'].str.strip()
            cotes['COTE0'] = cotes['2e cote'].str.strip()
            cotes['Cote'] = ''
            cotes['CLASSIF0'] = ''
            cotes['Erreur_API'] = ''
        elif (params_type == 'barcodes'):
            cotes = pd.read_excel(myfiletemp, usecols=['Code-barre'],
                              dtype=({'Code-barre' : str}), na_filter=False)
            cotes['Dewey'] = ''
            cotes['Cote'] = ''
            cotes['2e cote'] = ''
            cotes['Erreur_API'] = ''
            # recupération des infos sur Alma
            for i in range(cotes.shape[0]):
                classif = ''
                accession_number = ''
                my_id = str(cotes.iloc[i][0])
                # test du champ Code-barre
                if (my_id == ''):
                    print ('ERREUR : colonne Code-barre vide')
                    cotes.loc[cotes.index == i, 'Erreur_API'] = 'ERREUR : colonne Code-barre vide'
                    total_erreurs = total_erreurs + 1
                else :
                    # print(my_id)
                    headers = {'accept': 'application/json'}
                    try:
                        r = requests.get(url_api + my_id + '&apikey=' + apikey, headers=headers, timeout=mytimeout)
                    except Timeout:
                        print(my_id + ' | item_get_status : TIMEOUT')
                        cotes.loc[cotes.index == i, 'Erreur_API'] = 'ERREUR : recherche du item trop lent'
                        total_erreurs = total_erreurs + 1
                    else:
                        # print le statut de la réponse
                        # text_log = text_log + 'barcode : ' + my_id + ' | item_get_status : ' + str(r.status_code) + '\n'
                        # print(my_id + ' | item_get_status : ' + str(r.status_code))
                        if (r.status_code == 200):
                            json_str = r.content.decode('utf-8')
                            json_data = json.loads(json_str)
                            # classif et cote de gestion
                            if ('holding_data' in json_data):
                                if ('call_number' in json_data['holding_data']):
                                    call_number = json_data['holding_data']['call_number']
                                if ('accession_number' in json_data['holding_data']):
                                    accession_number = json_data['holding_data']['accession_number']
                                classif = call_number.replace(accession_number, '')
                                classif = classif.strip()
                            # print(my_id + ' - ' + classif + ' - ' + accession_number)
                            cotes.loc[cotes.index == i, 'Dewey'] = classif
                            cotes.loc[cotes.index == i, '2e cote'] = accession_number
                        else :
                            print ('ERREUR GET : ' + r.text)
                            cotes.loc[cotes.index == i, 'Erreur_API'] = 'ERREUR : item pas trouvé'
                            total_erreurs = total_erreurs + 1
            cotes['DW0'] = cotes['Dewey'].str.strip()
            cotes['COTE0'] = cotes['2e cote'].str.strip()
            cotes['CLASSIF0'] = cotes['Cote'].str.strip()
        else :
            cotes = pd.read_excel(myfiletemp, usecols=['Code-barre', 'Dewey', 'Cote', '2e cote'],
                              dtype=({'Code-barre' : str, 'Code-barre' : str, 'Dewey' : str, 'Cote' : str, '2e cote' : str}), na_filter=False)
            cotes['DW0'] = cotes['Dewey'].str.strip()
            cotes['COTE0'] = cotes['2e cote'].str.strip()
            cotes['CLASSIF0'] = cotes['Cote'].str.strip()
            cotes['Erreur_API'] = ''

        # remplacement de doubles epaces
        cotes['DW0'] = cotes['DW0'].str.replace('  ', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('  ', ' ')
        cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
        cotes['DW0'] = cotes['DW0'].str.replace('  ', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('  ', ' ')
        cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
        cotes['DW0'] = cotes['DW0'].str.replace('  ', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('  ', ' ')
        cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')

        # remplacement de tabs
        cotes['DW0'] = cotes['DW0'].str.replace('	', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('	', ' ')
        cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('	', ' ')


        # ## Découpage de la classification Dewey
        # Dewey : recherche de patterns
        # remplacement des erreurs , *
        cotes['DW0'] = cotes['DW0'].str.replace(',', ' ')
        cotes['DW0'] = cotes['DW0'].str.replace('*', ' ')

        # reindex
        cotes = cotes.reset_index(drop=True)
        cotes['DW1'] = ''
        cotes['DW2'] = ''
        cotes['DW3'] = ''
        cotes['DW4'] = ''
        cotes['DW5'] = ''
        cotes['DW6'] = ''
        cotes['Erreur_dewey'] = ''
        cotes['Erreur_classif'] = ''

        # découpage de la classif Dewey
        cotes['DW0'] = cotes['DW0'].fillna('')
        for i in cotes.index :
            ref = cotes.iloc[i]['DW0']
            # print(i)            
            if (ref != '') :                        
                if params_discipline == 'all' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                elif params_discipline == 'ang' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'ara' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dwa1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn1>[ 0-9]+)?(?P<dwa2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn2>[ 0-9]+)?(?P<dwa3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dwa1')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dwn1')
                        if pattern1.group('dwa2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwa2')
                        if pattern1.group('dwn2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwn2')
                        if pattern1.group('dwa3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwa3')
                        if pattern1.group('dwn3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                    
                elif params_discipline == 'esp' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ0-9]+) (?P<dw4>[0-9]+)(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9]+)(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern2.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern2.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern2.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern2.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern2.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern2.group('dw6')
                    elif pattern3:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern3.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern3.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern3.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern3.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern3.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern3.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'fra' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[0-9A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'grm' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)?(?P<dwa1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn1>[ 0-9]+)?(?P<dwa2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn2>[ 0-9]+)?(?P<dwa3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dwa1')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dwn1')
                        if pattern1.group('dwa2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwa2')
                        if pattern1.group('dwn2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwn2')
                        if pattern1.group('dwa3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwa3')
                        if pattern1.group('dwn3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                                
                elif params_discipline == 'ita' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'lat' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dwa1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn1>[ 0-9]+)?(?P<dwa2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn2>[ 0-9]+)?(?P<dwa3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dwa1')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dwn1')
                        if pattern1.group('dwa2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwa2')
                        if pattern1.group('dwn2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwn2')
                        if pattern1.group('dwa3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwa3')
                        if pattern1.group('dwn3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                

                elif params_discipline == 'phi' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9]+)(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4> [0-9]+)?(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern2.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern2.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern2.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern2.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern2.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern2.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'por' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dwa1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn1>[ 0-9]+)?(?P<dwa2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn2>[ 0-9]+)?(?P<dwa3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dwa1')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dwn1')
                        if pattern1.group('dwa2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwa2')
                        if pattern1.group('dwn2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern1.group('dwn2')
                        if pattern1.group('dwa3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwa3')
                        if pattern1.group('dwn3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern1.group('dwn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'rom' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'rus' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'the' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[0-9A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9A-Z\/\-]+)(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\/\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\/\.\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[0-9A-Za-zÀ-ÖØ-öø-ÿ]+ [0-9A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9A-Z\/\-]+)(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\/\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\/\.\-]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern2.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern2.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern2.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern2.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern2.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern2.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'mus' :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9]+)(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4> [0-9]+)?(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern2.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern2.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern2.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern2.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern2.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern2.group('dw6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                else :
                    pattern1 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[ A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<dw4>[0-9]+)(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4> [0-9]+)?(?P<dw5> [0-9A-Za-zÀ-ÖØ-öø-ÿ\-\.]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ\.\-]+)?', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dwa1>[ A-Za-zÀ-ÖØ-öø-ÿ\.\&\(\)]+)?(?P<dwn1>[ 0-9]+)?(?P<dwa2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn2>[ 0-9]+)?(?P<dwa3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dwn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern1.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern1.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern1.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern1.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern1.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern1.group('dw6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern2.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern2.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern2.group('dw3')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern2.group('dw4')
                        cotes.loc[cotes.index == i, 'DW5'] = pattern2.group('dw5')
                        cotes.loc[cotes.index == i, 'DW6'] = pattern2.group('dw6')
                    elif pattern3:
                        cotes.loc[cotes.index == i, 'DW1'] = pattern3.group('dw1')
                        cotes.loc[cotes.index == i, 'DW2'] = pattern3.group('dw2')
                        cotes.loc[cotes.index == i, 'DW3'] = pattern3.group('dwa1')
                        cotes.loc[cotes.index == i, 'DW4'] = pattern3.group('dwn1')
                        if pattern3.group('dwa2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern3.group('dwa2')
                        if pattern3.group('dwn2') :
                            cotes.loc[cotes.index == i, 'DW5'] = cotes.loc[cotes.index == i, 'DW5'] + pattern3.group('dwn2')
                        if pattern3.group('dwa3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern3.group('dwa3')
                        if pattern3.group('dwn3') :
                            cotes.loc[cotes.index == i, 'DW6'] = cotes.loc[cotes.index == i, 'DW6'] + pattern3.group('dwn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_dewey'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                   

            else:
                # print('Ref dewey vide')
                cotes.loc[(cotes['Dewey'].isna()) | (cotes['Dewey'] == ''), 'Erreur_dewey'] = 'Cellule Dewey vide'
        
        # supprimer les lignes sans dewey, ou avec des classif suspectes
        cotes['DW1'] = cotes['DW1'].fillna('')
        cotes['DW2'] = cotes['DW2'].fillna('')
        
        # test du premier élement dewey
        cotes.loc[(cotes['Dewey'].notna()) & (cotes['Dewey'] != '') & (cotes['DW1'] == ''), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Découpage Dewey avec premier élément vide'
        # test du deuxième élement dewey
        cotes.loc[(cotes['Dewey'].notna()) & (cotes['Dewey'] != '') & (cotes['DW2'] == '.'), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Découpage Dewey avec point et deuxième élément vide'
        # autres tests
        cotes.loc[(cotes['Dewey'].str.contains('\?')) | (cotes['Dewey'].str.contains('\]')) | (cotes['Dewey'].str.contains('vérifier')), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Cellule Dewey avec annotations'
        cotes.loc[(cotes['Dewey'].str.contains('http:')) | (cotes['Dewey'].str.contains('https:')), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Cellule Dewey contient un URL'
        cotes.loc[cotes['Dewey'].str.len() > 40, 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Cellule Dewey trop longue'
        cotes.loc[(cotes['Dewey'].notna()) & (cotes['Dewey'] != '') & (cotes['2e cote'].str.len() > 30), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Cellule de la cote de gestion trop longue'
        cotes.loc[(cotes['Dewey'].notna()) & (cotes['Dewey'] != '') & ((cotes['2e cote'].isna()) | (cotes['2e cote'].str.len() < 4)), 'Erreur_dewey'] = cotes['Erreur_dewey'] + ' - Cellule de la cote de gestion vide ou trop courte'
        cotes_problem1 = cotes.loc[cotes['Erreur_dewey'] != '']
        cotes_problem1['Imprimée'] = 'Non'
        cotes = cotes.loc[cotes['Dewey'].notna()]
        cotes = cotes.loc[cotes['Dewey'] != '']
        cotes = cotes.loc[cotes['DW1'] != '']
        # le deuxième élement peut être vide
        # cotes = cotes.loc[cotes['DW2'] != '']
        cotes = cotes.loc[cotes['DW2'] != '.']
        cotes = cotes.loc[~cotes['Dewey'].str.contains('\?')]
        cotes = cotes.loc[~cotes['Dewey'].str.contains('\]')]
        cotes = cotes.loc[~cotes['Dewey'].str.contains('vérifier')]
        cotes = cotes.loc[~cotes['Dewey'].str.contains('http:')]
        cotes = cotes.loc[~cotes['Dewey'].str.contains('https:')]
        cotes = cotes.loc[cotes['Dewey'].str.len() <= 40]
        cotes = cotes.loc[cotes['2e cote'].notna()]
        cotes = cotes.loc[cotes['2e cote'].str.len() <= 30]
        cotes = cotes.loc[cotes['2e cote'].str.len() >= 4]
        cotes = cotes.reset_index()

        # Dewey pour le tri : pattern1 = re.search('(?P<dw1>[0-9]+)(?P<dw2>[\.0-9]+)? (?P<dw3>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<dw4>[ 0-9]+)?(?P<dw5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<dw6>[ 0-9A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref)
        # numérique : group 1
        # lettres : tous les autres
        cotes['DW1'] = cotes['DW1'].str.strip()
        cotes['DW2'] = cotes['DW2'].str.strip()
        cotes['DW3'] = cotes['DW3'].str.strip()
        cotes['DW4'] = cotes['DW4'].str.strip()
        cotes['DW5'] = cotes['DW5'].str.strip()
        cotes['DW6'] = cotes['DW6'].str.strip()
        cotes['DWTRI'] = cotes['DW1'].str.rjust(5, fillchar='0') + cotes['DW2'].str.replace('.', '').fillna('0').str.ljust(10, fillchar='0') + cotes['DW3'].fillna('0').str.ljust(10, fillchar='0') + cotes['DW4'].fillna('0').str.ljust(10, fillchar='0') + cotes['DW5'].fillna('0').str.ljust(10, fillchar='0') + cotes['DW6'].fillna('0').str.ljust(10, fillchar='0')
        cotes['DWTRI'] = cotes['DWTRI'].str.upper()
        cotes['DWTRI'] = cotes['DWTRI'].str.replace(' ', '0')

        # Découpage de la classification ancienne
        cotes['CLASSIF1'] = ''
        cotes['CLASSIF2'] = ''
        cotes['CLASSIF3'] = ''
        cotes['CLASSIF4'] = ''
        cotes['CLASSIF5'] = ''
        cotes['CLASSIF6'] = ''
        cotes['CLASSIF7'] = ''
        cotes['CLASSIF8'] = ''
        cotes['CLASSIF9'] = ''
        cotes['CLASSIF10'] = ''
        cotes['CLASSIF11'] = ''
        if (params_type == 'reetiquetage'):
            # remplacement des erreurs
            cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(', ', ',')
            cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\* ', '*')
            cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\'', '')
            for i in cotes.index :
                ref = cotes.iloc[i]['CLASSIF0']
                # print(i)

                if params_discipline == 'all' :
                    pattern1 = re.search('^(?P<g1>[\/A-Z0-9\-]+) (?P<g2>[0-9a-z]+) (?P<g3>[A-Za-z\,]+)?(?P<g4>[ 0-9]+)?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ\.0-9]+)?\*(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<g1>[\/A-Z0-9\-]+) (?P<g2>[0-9a-z]+)\*(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<g1>[\/A-Z0-9\-]+)\*(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)', ref, re.MULTILINE)
                    pattern4 = re.search('^(?P<g1>[\/A-Z0-9\-]+) (?P<g3>[A-Za-z\,\*]+)?(?P<g4>[ 0-9]+)?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ0\.0-9]+)? (?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)', ref, re.MULTILINE)

                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern1.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern1.group('g6')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern2.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern2.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern2.group('g6')
                    elif pattern3:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern3.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern3.group('g6')
                    elif pattern4:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern4.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern4.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern4.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern4.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern4.group('g6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'ang' :
                    pattern1 = re.search('^(?P<g1>[A-Za-z\/]+) (?P<g2>[\/0-9A-Za-z\-]+)(?P<g3>,[A-Za-z ]+)?(?P<g4>[ 0-9]+)?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?\*(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ]+)', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<g1>[A-Za-z\/]+) (?P<g2>[\/0-9A-Za-z\-]+)(?P<g3>,[A-Za-z ]+)?(?P<g4>[ 0-9]+)?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<g1>[A-Za-z\/]+)\*(?P<g2>[\/0-9A-Za-z\-]+)(?P<g3>,[A-Za-z ]+)?(?P<g4>[ 0-9]+)?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<g6>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?', ref, re.MULTILINE)
                    if pattern1:
                        # print('1 - ' + ref)
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern1.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern1.group('g6')
                    elif pattern2:
                        # print('1 - ' + ref)
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern2.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern2.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern2.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern2.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern2.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern2.group('g6')
                    elif pattern3:
                        # print('1 - ' + ref)
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern3.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern3.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern3.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern3.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern3.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern3.group('g6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'ara' :
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\*', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\/', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(',', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(';', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(':', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('"', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    pattern1 = re.search('^(?P<g1>[^ ]+) (?P<g2a>[0-9]+)(?P<g2b>[\.0-9]+)?(?P<g3>[\-A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<ga1>[^0-9]+)?(?P<gn1>[ 0-9]+)?(?P<ga2>[^0-9]+)?(?P<gn2>[ 0-9]+)?(?P<ga3>[^0-9]+)?(?P<gn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        if pattern1.group('g2a') :
                            cotes.loc[cotes.index == i, 'CLASSIF2'] = cotes.loc[cotes.index == i, 'CLASSIF2'] + pattern1.group('g2a').rjust(3, '0')
                        if pattern1.group('g2b') :
                            cotes.loc[cotes.index == i, 'CLASSIF2'] = cotes.loc[cotes.index == i, 'CLASSIF2'] + pattern1.group('g2b').replace('.', '').rjust(3, '0')
                        else :
                            cotes.loc[cotes.index == i, 'CLASSIF2'] = cotes.loc[cotes.index == i, 'CLASSIF2'] + '000'
                        if pattern1.group('g3') :
                            cotes.loc[cotes.index == i, 'CLASSIF2'] = cotes.loc[cotes.index == i, 'CLASSIF2'] + pattern1.group('g3').replace('-', ' ')
                        if pattern1.group('ga1') :
                            cotes.loc[cotes.index == i, 'CLASSIF3'] = cotes.loc[cotes.index == i, 'CLASSIF3'] + pattern1.group('ga1')
                        if pattern1.group('gn1') :
                            cotes.loc[cotes.index == i, 'CLASSIF4'] = cotes.loc[cotes.index == i, 'CLASSIF4'] + pattern1.group('gn1')
                        if pattern1.group('ga2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('ga2')
                        if pattern1.group('gn2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('gn2')
                        if pattern1.group('ga3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('ga3')
                        if pattern1.group('gn3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('gn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                elif params_discipline == 'esp' :
                    pattern1 = re.search('^(?P<g1>[0-9]+)\/(?P<g2>[A-Z])?\*(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)\*(?P<g4>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<g1>[0-9]+)\/(?P<g2>[A-Z])?\*(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<g1>[0-9]+)(\/)?(?P<g2>[A-Z])?(\*)?(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)(\*)?(?P<g4>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern2.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern2.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern2.group('g3')
                    elif pattern3:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern3.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern3.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern3.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern3.group('g4')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'fra' :
                    pattern1 = re.search('^(?P<g1>[A-Z0-9]+)\/(?P<g2>[A-Za-z\-]+)(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)?(?P<g6>\*[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern1.group('g6')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'grm' :
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\*', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\/', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(',', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\.', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(';', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(':', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('"', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    pattern1 = re.search('^(?P<g1>[^ ]+) (?P<g2>[^ ]+)(?P<ga1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn1>[ 0-9]+)?(?P<ga2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn2>[ 0-9]+)?(?P<ga3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        if pattern1.group('ga1') :
                            cotes.loc[cotes.index == i, 'CLASSIF3'] = cotes.loc[cotes.index == i, 'CLASSIF3'] + pattern1.group('ga1')
                        if pattern1.group('gn1') :
                            cotes.loc[cotes.index == i, 'CLASSIF4'] = cotes.loc[cotes.index == i, 'CLASSIF4'] + pattern1.group('gn1')
                        if pattern1.group('ga2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('ga2')
                        if pattern1.group('gn2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('gn2')
                        if pattern1.group('ga3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('ga3')
                        if pattern1.group('gn3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('gn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                elif params_discipline == 'ita' :
                    pattern1 = re.search('^(?P<g1>[0-9]+)\/(?P<g2>[A-Z])?\*(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)\*(?P<g4>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)?', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<g1>[0-9]+)\/(?P<g2>[A-Z])?\*(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)', ref, re.MULTILINE)
                    pattern3 = re.search('^(?P<g1>[0-9]+)(\/)?(?P<g2>[A-Z])?(\*)?(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)(\*)?(?P<g4>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern2.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern2.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern2.group('g3')
                    elif pattern3:
                        # print('1 - ' + ref)
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern3.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern3.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern3.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern3.group('g4')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'lat' :
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\*', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\/', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(',', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\.', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(';', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(':', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('"', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    pattern1 = re.search('^(?P<g1>[^ ]+) (?P<g2>[^ ]+)(?P<ga1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn1>[ 0-9]+)?(?P<ga2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn2>[ 0-9]+)?(?P<ga3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        if pattern1.group('ga1') :
                            cotes.loc[cotes.index == i, 'CLASSIF3'] = cotes.loc[cotes.index == i, 'CLASSIF3'] + pattern1.group('ga1')
                        if pattern1.group('gn1') :
                            cotes.loc[cotes.index == i, 'CLASSIF4'] = cotes.loc[cotes.index == i, 'CLASSIF4'] + pattern1.group('gn1')
                        if pattern1.group('ga2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('ga2')
                        if pattern1.group('gn2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('gn2')
                        if pattern1.group('ga3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('ga3')
                        if pattern1.group('gn3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('gn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                        
                elif params_discipline == 'phi' :
                    pattern1 = re.search('^(?P<g1>[A-Za-z]+) (?P<g2>[0-9a-zA-Z\.\-]+) (?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9]+)', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'mus' :
                    pattern1 = re.search('^(?P<g1>[0-9a-zA-Z]+).(?P<g2>[0-9a-zA-Z\-]+).(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/]+)', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'por' :
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\*', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(',', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(';', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(':', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('"', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    pattern1 = re.search('^(?P<g1a>[0-9]+)(?P<g1b>[\.0-9]+)?\/(?P<g2>[A-Za-zÀ-ÖØ-öø-ÿ]+) (?P<ga1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn1>[ 0-9]+)?(?P<ga2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn2>[ 0-9]+)?(?P<ga3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        if pattern1.group('g1a') :
                            cotes.loc[cotes.index == i, 'CLASSIF1'] = cotes.loc[cotes.index == i, 'CLASSIF1'] + pattern1.group('g1a').rjust(3, '0')
                        if pattern1.group('g1b') :
                            cotes.loc[cotes.index == i, 'CLASSIF1'] = cotes.loc[cotes.index == i, 'CLASSIF1'] + pattern1.group('g1b').replace('.', '').ljust(3, '0')
                        else :
                            cotes.loc[cotes.index == i, 'CLASSIF1'] = cotes.loc[cotes.index == i, 'CLASSIF1'] + '000'
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        if pattern1.group('ga1') :
                            cotes.loc[cotes.index == i, 'CLASSIF3'] = cotes.loc[cotes.index == i, 'CLASSIF3'] + pattern1.group('ga1')
                        if pattern1.group('gn1') :
                            cotes.loc[cotes.index == i, 'CLASSIF4'] = cotes.loc[cotes.index == i, 'CLASSIF4'] + pattern1.group('gn1')
                        if pattern1.group('ga2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('ga2')
                        if pattern1.group('gn2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('gn2')
                        if pattern1.group('ga3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('ga3')
                        if pattern1.group('gn3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('gn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                elif params_discipline == 'rom' :
                    pattern1 = re.search('^(?P<g1>[0-9]+) (?P<g2>[A-Z])?\*(?P<g3>[A-Z]+) (?P<g4>[A-Z])?(?P<g5>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)', ref, re.MULTILINE)
                    pattern2 = re.search('^(?P<g1>[0-9]+) (?P<g2>[A-Z])?\*(?P<g3>[ A-Za-zÀ-ÖØ-öø-ÿ0-9\/\(\)\-]+)', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern1.group('g5')
                    elif pattern2:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern2.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern2.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern2.group('g3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'

                elif params_discipline == 'rus' :
                    pattern1 = re.search('^(?P<g1>[^ ]+) (?P<g2>[^\/]+)\/(?P<g3>[^ ]+) (?P<g4>[^\*]+)\*(?P<g5>.*$)', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern1.group('g5')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                elif params_discipline == 'the' :
                    pattern1 = re.search('^(?P<g1>[0-9]+)(?P<g2>\.[0-9]+)?(?P<g3>\([0-9]+\))?(?P<g4>\"[0-9\/\-]+\")?(?P<g5>\([0-9]+\))?(?P<g6>[A-Za-zÀ-ÖØ-öø-ÿ0-9]+)?(?P<g7>\([0-9]+\))?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        cotes.loc[cotes.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        cotes.loc[cotes.index == i, 'CLASSIF4'] = pattern1.group('g4')
                        cotes.loc[cotes.index == i, 'CLASSIF5'] = pattern1.group('g5')
                        cotes.loc[cotes.index == i, 'CLASSIF6'] = pattern1.group('g6')
                        cotes.loc[cotes.index == i, 'CLASSIF7'] = pattern1.group('g7')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'
                        
                else :
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\*', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\/', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(',', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('\.', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(';', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace(':', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('"', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('  ', ' ')
                    # remplacement du point utilisé en musicologie
                    cotes['CLASSIF0'] = cotes['CLASSIF0'].str.replace('.', ' ')
                    pattern1 = re.search('^(?P<g1>[^ ]+) (?P<g2>[^ ]+)(?P<ga1>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn1>[ 0-9]+)?(?P<ga2>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn2>[ 0-9]+)?(?P<ga3>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<gn3>[ 0-9]+)?', ref, re.MULTILINE)
                    if pattern1:
                        cotes.loc[cotes.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        cotes.loc[cotes.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        if pattern1.group('ga1') :
                            cotes.loc[cotes.index == i, 'CLASSIF3'] = cotes.loc[cotes.index == i, 'CLASSIF3'] + pattern1.group('ga1')
                        if pattern1.group('gn1') :
                            cotes.loc[cotes.index == i, 'CLASSIF4'] = cotes.loc[cotes.index == i, 'CLASSIF4'] + pattern1.group('gn1')
                        if pattern1.group('ga2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('ga2')
                        if pattern1.group('gn2') :
                            cotes.loc[cotes.index == i, 'CLASSIF5'] = cotes.loc[cotes.index == i, 'CLASSIF5'] + pattern1.group('gn2')
                        if pattern1.group('ga3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('ga3')
                        if pattern1.group('gn3') :
                            cotes.loc[cotes.index == i, 'CLASSIF6'] = cotes.loc[cotes.index == i, 'CLASSIF6'] + pattern1.group('gn3')
                    else :
                        # print('Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé')
                        cotes.loc[cotes.index == i, 'Erreur_classif'] = 'Ligne ' + str(i) + ' : Pattern "' + ref + '" non trouvé'


        # cotes avec problème de classif
        cotes_problem2 = cotes.loc[cotes['Erreur_classif'] != '']
        if len(cotes_problem2) != 0:
            cotes_problem2.loc[:, 'Imprimée'] = 'Oui'
        
        # concat des deux df avec problèmes
        cotes_problem = cotes_problem1.append(cotes_problem2)


        # export excel des lignes avec problèmes
        if cotes_problem.shape[0] > 0:
            cotes_problem[['Code-barre', '2e cote', 'Dewey', 'Cote', 'Erreur_dewey', 'Erreur_classif', 'Erreur_API', 'Imprimée']].to_excel(myfileproblems, index=True, encoding='UTF-8')

        cotes['CLASSIF3'] = cotes['CLASSIF3'].str.replace(',', '')

        # séparation groupe final
        # cotes[['CLASSIF9', 'CLASSIF10']] = cotes['CLASSIF9'].str.rsplit(' ', n=1, expand=True)

        # séparation groupe final
        # cotes[['CLASSIF10', 'CLASSIF11']] = cotes['CLASSIF10'].str.rsplit(' ', n=1, expand=True)

        # cotes
        cotes['COTE0'] = cotes['COTE0'].str.replace('  ', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace(',', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('*', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('/', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('-', ' ')
        cotes['COTE0'] = cotes['COTE0'].str.replace('=', ' ')
        if (cotes['COTE0'].str.contains(' ').any()) :
            cotes[['COTE1', 'COTE2']] = cotes['COTE0'].str.split(' ', n=1, expand=True)
            if (cotes['COTE2'].str.contains(' ').any()) :
                cotes[['COTE2', 'COTE3']] = cotes['COTE2'].str.split(' ', n=1, expand=True)
                if (cotes['COTE3'].str.contains(' ').any()) :
                    cotes[['COTE3', 'COTE4']] = cotes['COTE3'].str.split(' ', n=1, expand=True)
                    if (cotes['COTE4'].str.contains(' ').any()) :
                        cotes[['COTE4', 'COTE5']] = cotes['COTE4'].str.split(' ', n=1, expand=True)
                        if (cotes['COTE5'].str.contains(' ').any()) :
                            cotes[['COTE5', 'COTE6']] = cotes['COTE5'].str.split(' ', n=1, expand=True)
                            if (cotes['COTE6'].str.contains(' ').any()) :
                                cotes[['COTE6', 'COTE7']] = cotes['COTE6'].str.split(' ', n=1, expand=True)
            else :
                cotes['COTE3'] = ''
        else :
            cotes['COTE1'] = ''
            cotes['COTE2'] = ''
            cotes['COTE3'] = ''


        # Classif pour le tri : pattern1 = re.search('(?P<g1>[A-Za-z]+)(?P<g2>[\/0-9A-Za-z\-]+) (?P<g5>[A-Za-zÀ-ÖØ-öø-ÿ]+)(?P<g6>,[A-Za-zÀ-ÖØ-öø-ÿ]+)?(?P<g7>[ 0-9]+)?(?P<g8>[ A-Za-zÀ-ÖØ-öø-ÿ]+)?\*(?P<g9>[ A-Za-zÀ-ÖØ-öø-ÿ]+)', ref)
        cotes['CLASSIF1'] = cotes['CLASSIF1'].str.strip()
        cotes['CLASSIF2'] = cotes['CLASSIF2'].str.strip()
        cotes['CLASSIF3'] = cotes['CLASSIF3'].str.strip()
        cotes['CLASSIF4'] = cotes['CLASSIF4'].str.strip()
        cotes['CLASSIF5'] = cotes['CLASSIF5'].str.strip()
        cotes['CLASSIF6'] = cotes['CLASSIF6'].str.strip()
        cotes['CLASSIF7'] = cotes['CLASSIF7'].str.strip()
        cotes['CLASSIF8'] = cotes['CLASSIF8'].str.strip()
        cotes['CLASSIF9'] = cotes['CLASSIF9'].str.strip()
        cotes['CLASSIF10'] = cotes['CLASSIF10'].str.strip()
        cotes['CLASSIF11'] = cotes['CLASSIF11'].str.strip()
        if (params_discipline == 'esp') | (params_discipline == 'ita') | (params_discipline == 'rom'):
            cotes['CLASSIFTRI'] = cotes['CLASSIF1'].str.rjust(5, fillchar='0') + cotes['CLASSIF2'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF3'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF4'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF5'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF6'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF7'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF8'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF9'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF10'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF11'].fillna('0').str.ljust(8, fillchar='0')
        elif (params_discipline == 'por'):
            cotes['CLASSIFTRI'] = cotes['CLASSIF1'].str.ljust(5, fillchar='0') + cotes['CLASSIF2'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF3'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF4'].fillna('0').str.rjust(5, fillchar='0') + cotes['CLASSIF5'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF6'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF7'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF8'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF9'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF10'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF11'].fillna('0').str.ljust(8, fillchar='0')
        elif (params_discipline == 'lat'):
            if (cotes['CLASSIF4'].str.contains(' ').any()) :
                cotes[['CLASSIF4a', 'CLASSIF4b']] = cotes['CLASSIF4'].str.split(' ', n=1, expand=True)
                cotes['CLASSIFTRI'] = cotes['CLASSIF1'].str.ljust(5, fillchar='0') + cotes['CLASSIF2'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF3'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF4a'].fillna('0').str.rjust(5, '0') + cotes['CLASSIF4b'].fillna('0').str.rjust(3, '0') + cotes['CLASSIF5'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF6'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF7'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF8'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF9'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF10'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF11'].fillna('0').str.ljust(8, fillchar='0')
            else :
                cotes['CLASSIFTRI'] = cotes['CLASSIF1'].str.ljust(5, fillchar='0') + cotes['CLASSIF2'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF3'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF4'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF5'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF6'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF7'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF8'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF9'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF10'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF11'].fillna('0').str.ljust(8, fillchar='0')
        else :
            cotes['CLASSIFTRI'] = cotes['CLASSIF1'].str.ljust(5, fillchar='0') + cotes['CLASSIF2'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF3'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF4'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF5'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF6'].fillna('0').str.ljust(5, fillchar='0') + cotes['CLASSIF7'].fillna('0').str.rjust(8, fillchar='0') + cotes['CLASSIF8'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF9'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF10'].fillna('0').str.ljust(8, fillchar='0') + cotes['CLASSIF11'].fillna('0').str.ljust(8, fillchar='0')
        cotes['CLASSIFTRI'] = cotes['CLASSIFTRI'].str.replace(' ', '0')
        
        # normalisation pour les langues avec caractères non latin (ingore ou replace)
        cotes['CLASSIFTRI'] = cotes['CLASSIFTRI'].str.normalize('NFKD')
        cotes['CLASSIFTRI'] = cotes['CLASSIFTRI'].str.encode('ascii', 'ignore').str.decode('ascii')
        # uppercase
        cotes['CLASSIFTRI'] = cotes['CLASSIFTRI'].str.upper()

        # ## Découpage de la cote de gestion
        # Cote pour le tri : tous numériques sauf le premier
        # cotes['COTETRI'] = cotes['COTE1'].str.ljust(5, fillchar='0') + cotes['COTE2'].fillna('0').str.rjust(10, fillchar='0') + cotes['COTE3'].fillna('0').str.rjust(10, fillchar='0') + cotes['COTE4'].fillna('0').str.rjust(10, fillchar='0') + cotes['COTE5'].fillna('0').str.rjust(10, fillchar='0')
        cotes['COTETRI'] = cotes['COTE1'].str.ljust(5, fillchar='0') + cotes['COTE2'].fillna('0').str.rjust(10, fillchar='0') + cotes['COTE3'].fillna('0').str.rjust(10, fillchar='0')
        cotes['COTETRI'] = cotes['COTETRI'].str.upper()
        cotes['COTETRI'] = cotes['COTETRI'].str.replace(' ', '0')

        # tri
        # par dewey et cote
        # cotes_tri = cotes.sort_values(by=['DWTRI', 'COTETRI'])
        # par classif et cote
        # params : classifold, dewey, cote, barcode, excel
        if params_tri == 'classifold' :
            cotes_tri = cotes.sort_values(by=['CLASSIFTRI', 'COTETRI'])
        elif params_tri == 'dewey' :
            cotes_tri = cotes.sort_values(by=['DWTRI', 'COTETRI'])
        elif params_tri == 'cote' :
            cotes_tri = cotes.sort_values(by=['COTETRI', 'Code-barre'])
        elif params_tri == 'barcode' :
            cotes_tri = cotes.sort_values(by='Code-barre')
        elif params_tri == 'excel' :
            cotes_tri = cotes.sort_index()
        else :
            cotes_tri = cotes.sort_index()

        # reindex
        cotes_tri = cotes_tri.reset_index(drop=True)

        # export csv et excel
        # cotes_tri[['Code-barre', 'Dewey', 'Cote', '2e cote', 'DW1', 'DW2', 'DW3', 'DW4', 'DW5', 'DW6', 'DWTRI', 'CLASSIFTRI', 'COTETRI']].to_csv('bastions/prod/' + myfile + '_tri.csv', index=False, sep='\t', encoding='UTF-8')
        cotes_tri[['Code-barre', 'Dewey', 'Cote', '2e cote', 'DW1', 'DW2', 'DW3', 'DW4', 'DW5', 'DW6', 'DWTRI', 'CLASSIFTRI', 'COTETRI']].to_excel(myfileresults, index=True, encoding='UTF-8')

        # ## Génération des étiquettes

        # etiquettes à partir d'un fichier excel
        # df = pd.read_excel('bastions/etiquettes_bastions_allemand_tri_test.xlsx',
        # myfile = 'Anglais_impressions_20210426.xlsx'
        # df = pd.read_excel('bastions/prod/' + myfile + '_tri.xlsx', dtype={'Code-barre':str, 'DW1':str, 'DW2':str, 'DW3':str, 'DW4':str, 'DW5':str, 'DW6':str})
        # skiprows=[1])
        df = cotes_tri[['Code-barre', 'Dewey', 'Cote', '2e cote', 'DW1', 'DW2', 'DW3', 'DW4', 'DW5', 'DW6', 'DWTRI', 'CLASSIFTRI', 'COTETRI']]
        df = df.fillna('')

        df['COTE0'] = df['2e cote'].str.strip()
        df['COTE0'] = df['COTE0'].str.replace('/Sup', '/*Sup')
        df['COTE0'] = df['COTE0'].str.replace('/sup', '/*sup')
        df['COTE0'] = df['COTE0'].str.replace('/SUP', '/*SUP')
        df['COTE0'] = df['COTE0'].str.replace('/1/', '/*1/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/2/', '/*2/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/3/', '/*3/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/4/', '/*4/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/5/', '/*5/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/6/', '/*6/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/7/', '/*7/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/8/', '/*8/', 1)
        df['COTE0'] = df['COTE0'].str.replace('/9/', '/*9/', 1)
        if df['COTE0'].str.contains(' ').any() :
            df[['COTE1', 'COTE2']] = df['COTE0'].str.split(' ', n=1, expand=True)
        else :
            df['COTE2'] = ''
            
        # supplement ou cotes longues
        if df['COTE2'].str.contains('\*').any() :
            df[['COTE2', 'COTE3']] = df['COTE2'].str.split('*', n=1, expand=True)
            df['COTE3'] = df['COTE3'].str.replace('*', '')
        else :
            df['COTE3'] = ''

        # ajout des lignes vides en cas de skip > 0
        df['Skip'] = 0
        if params_skip.isnumeric():
            params_skip_int = int(params_skip)
        else :
            params_skip_int = 0
        if params_skip_int > 0:
            skip_rows_cols = ['Code-barre', 'Dewey']
            skip_rows = pd.DataFrame(columns = skip_rows_cols)
            for k in range(params_skip_int):
                skip_rows = skip_rows.append(pd.Series(), ignore_index=True)
            skip_rows['Skip'] = 1
            # append rows
            df = pd.concat([skip_rows, df], sort=True).reset_index(drop=True)

        df = df.fillna('')

        with open(myfilelatexrecto, 'w', encoding='utf-8') as file:
            file.write('% LaTeX2e source file\n')
            file.write('%\n')
            file.write('\\documentclass[a4paper,12pt,landscape]{article}\n')
            file.write('\\usepackage[scaled=0.92]{helvet}\n')
            file.write('\\usepackage{courier}\n')
            file.write('\\usepackage{graphicx}\n')
            file.write('\\usepackage{lscape}\n')
            file.write('\\normalfont\n')
            file.write('\\usepackage[newdimens]{labels}\n')
            file.write('% \LabelGridtrue\n')
            if params_format == 'herma' :
                file.write('\\LabelCols=8%\n')
                file.write('\\LabelRows=3%\n')
                file.write('\\LeftPageMargin=4mm%\n')
                file.write('\\RightPageMargin=4mm%\n')
                file.write('\\TopPageMargin=0mm%\n')
                file.write('\\BottomPageMargin=0mm%\n')
                file.write('\\TopLabelBorder=4mm%\n')
                file.write('\\LeftLabelBorder=6mm%\n')
                file.write('\\RightLabelBorder=2mm%\n')
                file.write('\\BottomLabelBorder=2mm%\n')
            else :
                file.write('\\LabelCols=8%\n')
                file.write('\\LabelRows=3%\n')
                file.write('\\LeftPageMargin=13mm%\n')
                file.write('\\RightPageMargin=13mm%\n')
                file.write('\\TopPageMargin=7mm%\n')
                file.write('\\BottomPageMargin=7mm%\n')
                file.write('\\TopLabelBorder=4mm%\n')
                file.write('\\LeftLabelBorder=6mm%\n')
                file.write('\\RightLabelBorder=2mm%\n')
                file.write('\\BottomLabelBorder=2mm%\n')
            file.write('\\begin{document}\n')
            file.write('\\normalsize\\sf\n')
            file.write('\\begin{labels}\n')
            for i in df.index :
                cote1_extra = ''
                if (params_decoupedewey2 == 'yes'):
                    decoupedewey2n = int(params_decoupedewey2n)
                    cote1_b = df.iloc[i]['DW2']
                    if cote1_b[0:1] == '.':
                        cote1_b = cote1_b[1:]
                    if (len(cote1_b) > decoupedewey2n):
                        cote1 = df.iloc[i]['DW1'] + '.'
                        cote1_extra = cote1_b
                    else :
                        cote1 = df.iloc[i]['DW1'] + df.iloc[i]['DW2']
                else :
                    cote1 = df.iloc[i]['DW1'] + df.iloc[i]['DW2']
                if (' ' in df.iloc[i]['DW4']) :
                    cote2_orig = df.iloc[i]['DW3'] + ' ' + df.iloc[i]['DW4'].split(' ', 1)[0]
                    cote3_orig = df.iloc[i]['DW4'].split(' ', 1)[1] + ' ' + df.iloc[i]['DW5'] + ' ' + df.iloc[i]['DW6']
                else :
                    cote2_orig = df.iloc[i]['DW3'] + ' ' + df.iloc[i]['DW4']
                    cote3_orig = df.iloc[i]['DW5'] + ' ' + df.iloc[i]['DW6']
                cote4 = df.iloc[i]['COTE1']
                cote5 = df.iloc[i]['COTE2']
                cote6 = df.iloc[i]['COTE3']
                cote2_extra = ''
                cote3_extra = ''
                cote2_orig = cote2_orig.strip()
                cote3_orig = cote3_orig.strip()
                if (len(cote2_orig) > 8) & (' ' in cote2_orig) :
                    cote2 = cote2_orig.split(' ', 1)[0]
                    cote2_extra = cote2_orig.split(' ', 1)[1]
                else :
                    cote2 = cote2_orig
                if (len(cote3_orig) > 8) & (' ' in cote3_orig) :
                    cote3 = cote3_orig.split(' ', 1)[0]
                    cote3_extra = cote3_orig.split(' ', 1)[1]
                else :
                    cote3 = cote3_orig
                # échapper les caractères spéciaux dans la DW3 (& . () etc.)
                cote2 = re.escape(cote2)
                # print(cote)
                # cote
                file.write('\\begin{center}\n')
                file.write('\\large\\textbf{ ' + cote1 + ' }\n')
                if (cote1_extra != '') :
                    file.write('\\large\\textbf{ ' + cote1_extra + ' }\n')
                file.write('\\large\\textbf{ ' + cote2 + ' }\n')
                if (cote2_extra != '') :
                    file.write('\\large\\textbf{ ' + cote2_extra + ' }\n')
                if (cote3 == ''):
                    if (cote3_extra == ''):      
                        file.write('\\large\\textbf{  }\n')
                else :
                    file.write('\\large\\textbf{ ' + cote3 + ' }\n')
                if (cote3_extra != '') :
                    file.write('\\large\\textbf{ ' + cote3_extra + ' }\n')
                if (df.iloc[i]['Skip'] != 1):
                    file.write('\\underline{\\hspace{2cm}}\n')
                if (len(cote5) > 9) :
                    file.write('\\normalsize{ ' + cote4 + ' }\n')
                    file.write('\\normalsize{ ' + cote5 + ' }\n')
                else :
                    file.write('\\large{ ' + cote4 + ' }\n')
                    file.write('\\large{ ' + cote5 + ' }\n')
                if (df.iloc[i]['COTE3'] != '') :
                    file.write('\\large{ ' + cote6 + ' }\n')
                file.write('\\end{center}\n')
                file.write('\n')
            file.write('\\end{labels}\n')
            file.write('\\end{document}\n')

        # découpage de la classif pour le verso
        if (params_type == 'reetiquetage'):
            if params_discipline == 'the':
                df['CLASSIF1'] = ''
                df['CLASSIF2'] = ''
                df['CLASSIF3'] = ''
                df['CLASSIF4'] = ''
                df['CLASSIF5'] = ''
                df['CLASSIF6'] = ''
                df['CLASSIF0'] = df['Cote'].str.strip()
                for i in df.index :
                    ref = df.iloc[i]['CLASSIF0']
                    pattern1 = re.search('(?P<g1>[0-9\.\(\)]+)(?P<g2>[0-9\"\/\-\(\)]+)?(?P<g3>[A-Za-zÀ-ÖØ-öø-ÿ0-9][A-Za-zÀ-ÖØ-öø-ÿ0-9][A-Za-zÀ-ÖØ-öø-ÿ0-9][A-Za-zÀ-ÖØ-öø-ÿ0-9])?(?P<g4>[A-Za-zÀ-ÖØ-öø-ÿ0-9\=\/\-\.\(\)]+)?', ref)
                    if pattern1:
                        df.loc[df.index == i, 'CLASSIF1'] = pattern1.group('g1')
                        df.loc[df.index == i, 'CLASSIF2'] = pattern1.group('g2')
                        df.loc[df.index == i, 'CLASSIF3'] = pattern1.group('g3')
                        df.loc[df.index == i, 'CLASSIF4'] = pattern1.group('g4')
                    else :
                        if ' ' in df.iloc[i]['CLASSIF0'] :
                            df.loc[df.index == i, 'CLASSIF1'] = df.iloc[i]['CLASSIF0'].split(' ')[0]
                            df.loc[df.index == i, 'CLASSIF2'] = df.iloc[i]['CLASSIF0'].split(' ')[1]
                        else :
                            df.loc[df.index == i, 'CLASSIF1'] = df.iloc[i]['CLASSIF0']
            elif params_discipline == 'ara':
                df['CLASSIF1'] = ''
                df['CLASSIF2'] = ''
                df['CLASSIF3'] = ''
                df['CLASSIF4'] = ''
                df['CLASSIF5'] = ''
                df['CLASSIF6'] = ''
                df['CLASSIF0'] = df['Cote'].str.strip()
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('*', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('{', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('}', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('=', ' ')
                if (df['CLASSIF0'].str.contains(' ').any()) :
                    df[['CLASSIF1', 'CLASSIF2']] = df['CLASSIF0'].str.split(' ', n=1, expand=True)
                    if (df['CLASSIF2'].str.contains(' ').any()) :
                        df[['CLASSIF2', 'CLASSIF3']] = df['CLASSIF2'].str.split(' ', n=1, expand=True)
                        if (df['CLASSIF3'].str.contains(' ').any()) :
                            df[['CLASSIF3', 'CLASSIF4']] = df['CLASSIF3'].str.split(' ', n=1, expand=True)
                            if (df['CLASSIF4'].str.contains(' ').any()) :
                                df[['CLASSIF4', 'CLASSIF5']] = df['CLASSIF4'].str.split(' ', n=1, expand=True)
                                if (df['CLASSIF5'].str.contains(' ').any()) :
                                    df[['CLASSIF5', 'CLASSIF6']] = df['CLASSIF5'].str.split(' ', n=1, expand=True)
                                    
            elif params_discipline == 'mus':
                df['CLASSIF1'] = ''
                df['CLASSIF2'] = ''
                df['CLASSIF3'] = ''
                df['CLASSIF4'] = ''
                df['CLASSIF5'] = ''
                df['CLASSIF6'] = ''
                df['CLASSIF0'] = df['Cote'].str.strip()
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('*', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('{', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('}', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('=', ' ')
                if (df['CLASSIF0'].str.contains('.').any()) :
                    df[['CLASSIF1', 'CLASSIF2']] = df['CLASSIF0'].str.split('.', n=1, expand=True)
                    if (df['CLASSIF2'].str.contains('.').any()) :
                        df[['CLASSIF2', 'CLASSIF3']] = df['CLASSIF2'].str.split('.', n=1, expand=True)
                        if (df['CLASSIF3'].str.contains('.').any()) :
                            df[['CLASSIF3', 'CLASSIF4']] = df['CLASSIF3'].str.split('.', n=1, expand=True)
                                    
            else :
                df['CLASSIF1'] = ''
                df['CLASSIF2'] = ''
                df['CLASSIF3'] = ''
                df['CLASSIF4'] = ''
                df['CLASSIF5'] = ''
                df['CLASSIF6'] = ''
                df['CLASSIF0'] = df['Cote'].str.strip()
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('*', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(':', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('{', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('}', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('=', ' ')
                # remplacement des caractères de russe et arabe qui posent problème
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(u'\u0307', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(u'\u02B9', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(u'\u0410', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(u'\u030A', ' ')
                df['CLASSIF0'] = df['CLASSIF0'].str.replace(u'\u02BE', ' ')
                # remplacement du point utilisé en musicologie
                df['CLASSIF0'] = df['CLASSIF0'].str.replace('.', ' ')
                if (df['CLASSIF0'].str.contains(' ').any()) :
                    df[['CLASSIF1', 'CLASSIF2']] = df['CLASSIF0'].str.split(' ', n=1, expand=True)
                    if (df['CLASSIF2'].str.contains(' ').any()) :
                        df[['CLASSIF2', 'CLASSIF3']] = df['CLASSIF2'].str.split(' ', n=1, expand=True)
                        if (df['CLASSIF3'].str.contains(' ').any()) :
                            df[['CLASSIF3', 'CLASSIF4']] = df['CLASSIF3'].str.split(' ', n=1, expand=True)
                            if (df['CLASSIF4'].str.contains(' ').any()) :
                                df[['CLASSIF4', 'CLASSIF5']] = df['CLASSIF4'].str.split(' ', n=1, expand=True)
                                if (df['CLASSIF5'].str.contains(' ').any()) :
                                    df[['CLASSIF5', 'CLASSIF6']] = df['CLASSIF5'].str.split(' ', n=1, expand=True)
        else :
            df['CLASSIF0'] = ''
            df['CLASSIF1'] = ''
            df['CLASSIF2'] = ''
            df['CLASSIF3'] = ''
            df['CLASSIF4'] = ''
            df['CLASSIF5'] = ''
            df['CLASSIF6'] = ''
        df = df.fillna('')
        
        # verso si il y a des champs à afficher
        if (params_verso1 == '') and (params_verso2 == '') and (params_verso3 == '') and (params_verso4 == ''):
            # Ne pas générer de fichier pour le verso
            fileverso = 0
        else :
            fileverso = 1
            # verso avec écriture en mirroir
            if params_miroir == 'miroir' :
                with open(myfilelatexverso, 'w', encoding='utf-8') as file:
                    file.write('% LaTeX2e source file\n')
                    file.write('%\n')
                    file.write('\\documentclass[a4paper,12pt,landscape]{article}\n')
                    file.write('\\usepackage[scaled=0.92]{helvet}\n')
                    file.write('\\usepackage{courier}\n')
                    file.write('\\usepackage{graphicx}\n')
                    file.write('\\usepackage{lscape}\n')
                    file.write('\\normalfont\n')
                    file.write('\\usepackage[newdimens]{labels}\n')
                    file.write('% \LabelGridtrue\n')
                    if params_format == 'herma' :
                        file.write('\\LabelCols=8%\n')
                        file.write('\\LabelRows=3%\n')
                        file.write('\\LeftPageMargin=13mm%\n')
                        file.write('\\RightPageMargin=13mm%\n')
                        file.write('\\TopPageMargin=7mm%\n')
                        file.write('\\BottomPageMargin=7mm%\n')
                        file.write('\\TopLabelBorder=4mm%\n')
                        file.write('\\LeftLabelBorder=2mm%\n')
                        file.write('\\RightLabelBorder=6mm%\n')
                        file.write('\\BottomLabelBorder=2mm%\n')
                    else :
                        file.write('\\LabelCols=8%\n')
                        file.write('\\LabelRows=3%\n')
                        file.write('\\LeftPageMargin=4mm%\n')
                        file.write('\\RightPageMargin=4mm%\n')
                        file.write('\\TopPageMargin=0mm%\n')
                        file.write('\\BottomPageMargin=0mm%\n')
                        file.write('\\TopLabelBorder=4mm%\n')
                        file.write('\\LeftLabelBorder=2mm%\n')
                        file.write('\\RightLabelBorder=6mm%\n')
                        file.write('\\BottomLabelBorder=2mm%\n')
                    file.write('\\begin{document}\n')
                    file.write('\\normalsize\\sf\n')
                    file.write('\\begin{labels}\n')
                    for i in range(0, df.shape[0], 8):
                        # print(i)
                        # cote
                        if (i+7 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['DW1'] + df.iloc[i+7]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['DW3'] + df.iloc[i+7]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['DW5'] + df.iloc[i+7]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+7]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+7]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Large{   }\n')
                            file.write('\\Large{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+6 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['DW1'] + df.iloc[i+6]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['DW3'] + df.iloc[i+6]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['DW5'] + df.iloc[i+6]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+6]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+6]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+5 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['DW1'] + df.iloc[i+5]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['DW3'] + df.iloc[i+5]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['DW5'] + df.iloc[i+5]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+5]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+5]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+4 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['DW1'] + df.iloc[i+4]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['DW3'] + df.iloc[i+4]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['DW5'] + df.iloc[i+4]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+4]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+4]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+3 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['DW1'] + df.iloc[i+3]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['DW3'] + df.iloc[i+3]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['DW5'] + df.iloc[i+3]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+3]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+3]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+2 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['DW1'] + df.iloc[i+2]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['DW3'] + df.iloc[i+2]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['DW5'] + df.iloc[i+2]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+2]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+2]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        if (i+1 < df.shape[0]):
                            file.write('\\begin{flushright}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF3'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF5'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['CLASSIF6'] + '}}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['DW1'] + df.iloc[i+1]['DW2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['DW3'] + df.iloc[i+1]['DW4'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['DW5'] + df.iloc[i+1]['DW6'] + '}}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['COTE1'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['COTE2'] + '}}\n')
                                file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i+1]['COTE3'] + '}}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i+1]['Code-barre'] + '}}\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{flushright}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{flushright}\n')
                            file.write('\n')
                        file.write('\\begin{flushright}\n')
                        if params_verso1 == 'classifold' :
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF1'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF2'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF3'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF4'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF5'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['CLASSIF6'] + '}}\n')
                        if params_verso2 == 'dewey' :
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['DW1'] + df.iloc[i]['DW2'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['DW3'] + df.iloc[i]['DW4'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['DW5'] + df.iloc[i]['DW6'] + '}}\n')
                        if params_verso3 == 'cote' :
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['COTE1'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['COTE2'] + '}}\n')
                            file.write('\\reflectbox{\\Large\\textbf{' + df.iloc[i]['COTE3'] + '}}\n')
                        if params_verso4 == 'barcode' :
                            file.write('\\reflectbox{\\large\\textbf{' + df.iloc[i]['Code-barre'] + '}}\n')
                        file.write('\\end{flushright}\n')
                        file.write('\n')
                    file.write('\\end{labels}\n')
                    file.write('\\end{document}\n')
            # verso avec écriture normale
            else :
                with open(myfilelatexverso, 'w', encoding='utf-8') as file:
                    file.write('% LaTeX2e source file\n')
                    file.write('%\n')
                    file.write('\\documentclass[a4paper,12pt,landscape]{article}\n')
                    file.write('\\usepackage[scaled=0.92]{helvet}\n')
                    file.write('\\usepackage{courier}\n')
                    file.write('\\usepackage{graphicx}\n')
                    file.write('\\usepackage{lscape}\n')
                    file.write('\\normalfont\n')
                    file.write('\\usepackage[newdimens]{labels}\n')
                    file.write('% \LabelGridtrue\n')
                    if params_format == 'herma' :
                        file.write('\\LabelCols=8%\n')
                        file.write('\\LabelRows=3%\n')
                        file.write('\\LeftPageMargin=13mm%\n')
                        file.write('\\RightPageMargin=13mm%\n')
                        file.write('\\TopPageMargin=7mm%\n')
                        file.write('\\BottomPageMargin=7mm%\n')
                        file.write('\\TopLabelBorder=4mm%\n')
                        file.write('\\LeftLabelBorder=2mm%\n')
                        file.write('\\RightLabelBorder=6mm%\n')
                        file.write('\\BottomLabelBorder=2mm%\n')
                    else :
                        file.write('\\LabelCols=8%\n')
                        file.write('\\LabelRows=3%\n')
                        file.write('\\LeftPageMargin=4mm%\n')
                        file.write('\\RightPageMargin=4mm%\n')
                        file.write('\\TopPageMargin=0mm%\n')
                        file.write('\\BottomPageMargin=0mm%\n')
                        file.write('\\TopLabelBorder=4mm%\n')
                        file.write('\\LeftLabelBorder=2mm%\n')
                        file.write('\\RightLabelBorder=6mm%\n')
                        file.write('\\BottomLabelBorder=2mm%\n')
                    file.write('\\begin{document}\n')
                    file.write('\\normalsize\\sf\n')
                    file.write('\\begin{labels}\n')
                    for i in range(0, df.shape[0], 8):
                        # print(i)
                        # cote
                        if (i+7 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['DW1'] + df.iloc[i+7]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['DW3'] + df.iloc[i+7]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['DW5'] + df.iloc[i+7]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+7]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+7]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Large{   }\n')
                            file.write('\\Large{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+6 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['DW1'] + df.iloc[i+6]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['DW3'] + df.iloc[i+6]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['DW5'] + df.iloc[i+6]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+6]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+6]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+5 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['DW1'] + df.iloc[i+5]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['DW3'] + df.iloc[i+5]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['DW5'] + df.iloc[i+5]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+5]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+5]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+4 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['DW1'] + df.iloc[i+4]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['DW3'] + df.iloc[i+4]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['DW5'] + df.iloc[i+4]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+4]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+4]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+3 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['DW1'] + df.iloc[i+3]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['DW3'] + df.iloc[i+3]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['DW5'] + df.iloc[i+3]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+3]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+3]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+2 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['DW1'] + df.iloc[i+2]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['DW3'] + df.iloc[i+2]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['DW5'] + df.iloc[i+2]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+2]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+2]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        if (i+1 < df.shape[0]):
                            file.write('\\begin{center}\n')
                            if params_verso1 == 'classifold' :
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF3'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF5'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['CLASSIF6'] + '}\n')
                            if params_verso2 == 'dewey' :
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['DW1'] + df.iloc[i+1]['DW2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['DW3'] + df.iloc[i+1]['DW4'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['DW5'] + df.iloc[i+1]['DW6'] + '}\n')
                            if params_verso3 == 'cote' :
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['COTE1'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['COTE2'] + '}\n')
                                file.write('\\Large\\textbf{' + df.iloc[i+1]['COTE3'] + '}\n')
                            if params_verso4 == 'barcode' :
                                file.write('\\large\\textbf{' + df.iloc[i+1]['Code-barre'] + '}\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        else :
                            file.write('\\begin{center}\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\Huge{   }\n')
                            file.write('\\end{center}\n')
                            file.write('\n')
                        file.write('\\begin{center}\n')
                        if params_verso1 == 'classifold' :
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF1'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF2'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF3'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF4'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF5'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['CLASSIF6'] + '}\n')
                        if params_verso2 == 'dewey' :
                            file.write('\\Large\\textbf{' + df.iloc[i]['DW1'] + df.iloc[i]['DW2'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['DW3'] + df.iloc[i]['DW4'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['DW5'] + df.iloc[i]['DW6'] + '}\n')
                        if params_verso3 == 'cote' :
                            file.write('\\Large\\textbf{' + df.iloc[i]['COTE1'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['COTE2'] + '}\n')
                            file.write('\\Large\\textbf{' + df.iloc[i]['COTE3'] + '}\n')
                        if params_verso4 == 'barcode' :
                            file.write('\\large\\textbf{' + df.iloc[i]['Code-barre'] + '}\n')
                        file.write('\\end{center}\n')
                        file.write('\n')
                    file.write('\\end{labels}\n')
                    file.write('\\end{document}\n')
    
if (cols_ok == 1) :
    # Latex -> PDF

    # Fichiers in et out recto
    # monfichierin1 = 'etiquettes_Espagnol_impression_20210722.xlsx_recto.tex'
    monfichierout1 = myfilelatexrecto.replace('.tex', '.pdf')
    monfichierlog1 = myfilelatexrecto.replace('.tex', '.log')
    monfichieraux1 = myfilelatexrecto.replace('.tex', '.aux')
    myfilegen1 = monfichierout1.replace('labels/latex', 'labels/script')
    myfileout1 = monfichierout1.replace('labels/latex', 'labels/pdf')
    monfichierlog1 = monfichierlog1.replace('labels/latex', 'labels/script')
    monfichieraux1 = monfichieraux1.replace('labels/latex', 'labels/script')
    myfilelog1 = monfichierlog1.replace('labels/script', 'labels/script/logs')
    myfileaux1 = monfichieraux1.replace('labels/script', 'labels/script/logs')

    # Fichiers in et out verso
    # monfichierin2 = 'etiquettes_Espagnol_impression_20210722.xlsx_verso.tex'
    monfichierout2 = myfilelatexverso.replace('.tex', '.pdf')
    monfichierlog2 = myfilelatexverso.replace('.tex', '.log')
    monfichieraux2 = myfilelatexverso.replace('.tex', '.aux')
    myfilegen2 = monfichierout2.replace('labels/latex', 'labels/script')
    myfileout2 = monfichierout2.replace('labels/latex', 'labels/pdf')
    monfichierlog2 = monfichierlog2.replace('labels/latex', 'labels/script')
    monfichieraux2 = monfichieraux2.replace('labels/latex', 'labels/script')
    myfilelog2 = monfichierlog2.replace('labels/script', 'labels/script/logs')
    myfileaux2 = monfichieraux2.replace('labels/script', 'labels/script/logs')

    # compile TeX file recto -interaction=nonstopmode
    subprocess.run(['pdflatex', '-interaction=batchmode', myfilelatexrecto])

    # check if PDF is successfully generated
    if not os.path.exists(myfilegen1):
        print('PDF recto not found at ' + myfilegen1)
        mesresults = mesresults + 'Le fichier recto n\'a pas pu être traité à cause de l\'erreur suivant : \n\n'
        mesresults = mesresults + ' - Fichier introuvable\n\n'
    else :
        print('PDF recto OK')
        # deplacer le fichier
        shutil.move(myfilegen1, myfileout1)
        shutil.move(monfichierlog1, myfilelog1) 
        shutil.move(monfichieraux1, myfileaux1)
        mesresults = mesresults + ' - Etiquettes du fichier PDF recto OK\n'

    if fileverso == 1:
        # compile TeX file verso
        subprocess.run(['pdflatex', '-interaction=batchmode', myfilelatexverso])

        # check if PDF is successfully generated
        if not os.path.exists(myfilegen2):
            print('PDF verso not found at ' + myfilegen2)
            mesresults = mesresults + 'Le fichier verso n\'a pas pu être traité à cause de l\'erreur suivant : \n\n'
            mesresults = mesresults + ' - Fichier introuvable\n\n'
        else :
            print('PDF verso OK')
            # deplacer le fichier
            shutil.move(myfilegen2, myfileout2)
            shutil.move(monfichierlog2, myfilelog2) 
            shutil.move(monfichieraux2, myfileaux2)
            mesresults = mesresults + ' - Etiquettes du fichier PDF verso OK\n'
    else :
        print('PDF verso non généré (aucun champ choisi)')
        mesresults = mesresults + ' - Etiquettes du fichier PDF verso non générées (aucun champ choisi)\n'
else :
    print('ERREUR : ' + mon_erreur)
    mesresults = mesresults + 'Le fichier excel n\'a pas pu être traité à cause de l\'erreur suivant : \n\n'
    mesresults = mesresults + ' - ' + mon_erreur

# résultat pour l'email
# lignes avec item OK
# mesresults = mesresults + ' - Total de lignes traitées : ' + str(total_lignes) + '\n'
# mesresults = mesresults + ' - Lignes avec item modifié avec succès : ' + str(total_item_ok) + '\n'
# mesresults = mesresults + ' - Lignes avec holding modifié avec succès : ' + str(total_hold_ok) + '\n'
# mesresults = mesresults + ' - Lignes avec erreur (code barre introuvable ou autre) : ' + str(total_erreurs) + '\n\n'

    
# email avec le résultat
import batch_email
batch_email.notification(monfichier, monemail, mesresults)

# déplacement du fichier
shutil.move(myfiletemp, myfiledone)

# fin
t2 = datetime.datetime.now()
# log print nom du fichier et time end
print (monfichier + ' | end ' + t2.strftime('%Y-%m-%d %H:%M:%S'))

