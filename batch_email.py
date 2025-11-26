#!/usr/bin/env python
# coding: utf-8
# Pablo Iriarte / UNIGE - CODIS, avril 2021

def notification(mailfile, mailuser, mailresults):
    import smtplib
    from email.message import EmailMessage
    from time import sleep
    print ('notification email lancée')
    msg = EmailMessage()
    myfilepart = mailfile.split('_;_')
    emailbody = 'Le script de génération d\'étiquettes est terminé, voici le résultat\n\n'
    emailbody = emailbody + 'User : ' + myfilepart[3] + '\n'
    emailbody = emailbody + 'Fichier : ' + myfilepart[4] + '\n'
    emailbody = emailbody + 'Date et heure : ' + myfilepart[1] + '\n'
    emailbody = emailbody + 'Résultat : \n\n'
    emailbody = emailbody + mailresults
    emailbody = emailbody + '\n\n'
    emailbody = emailbody + 'Les fichiers générés sont disponibles ici :\n\n'
    emailbody = emailbody + 'https://dis.unige.ch/slsp/outils/etiquettes.php?page=results\n\n'
    msg.set_content(emailbody)
    msg['Subject'] = 'Génération d\'étiquettes terminée pour le fichier ' + myfilepart[4]
    msg['From'] = 'noreply@unige.ch'
    # msg['To'] = 'pablo.iriarte@unige.ch'
    msg['To'] = mailuser

    # Send the message via our own SMTP server.
    s = smtplib.SMTP('localhost')
    s.send_message(msg)
    s.quit()
    print ('notification email finalisée')