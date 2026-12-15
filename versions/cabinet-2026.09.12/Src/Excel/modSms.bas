Attribute VB_Name = "modSms"
Option Explicit

Private Const TITRE_SMS As String = "Envoi de SMS"
Private Const SUIVI_SMS As String = "Pour consulter le suivi, rouvrez « Envoi de SMS » et sélectionnez le même patient."

Public Sub UI_EnvoiSMS()
    On Error GoTo ApercuImpossible
    Dim patient As Object, apercu As Object, p As Object, resultat As Object
    Dim id As String
    Set patient = modUI.ChoisirPatientX()
    If patient Is Nothing Then Exit Sub
    id = CStr(patient("ID"))
    Set apercu = modServiceNas.CommandeID("sms.preview", id)
    If Len(id) = 0 Or CStr(apercu("ID")) <> id Then GoTo ApercuImpossible
    If Not apercu.Exists("Blocage") Then GoTo ApercuImpossible
    If Not ConfirmerSms(apercu) Then Exit Sub

    ' Le NAS revalide l'aperçu. Excel ne choisit ni destinataire libre, ni texte, ni mode.
    Set p = modServiceNas.Parametres()
    p("id") = id
    p("validation") = CStr(apercu("Validation"))
    p("confirme") = True
    On Error GoTo EnvoiNonConfirme
    Set resultat = modServiceNas.Appeler("sms.send", p)
    If Len(CStr(resultat("Detail"))) = 0 Then GoTo EnvoiNonConfirme
    Select Case CStr(resultat("Statut"))
        Case "simule"
            MsgBox "Simulation terminée. Aucun SMS envoyé.", vbInformation, TITRE_SMS
        Case "accepte", "livre"
            MsgBox resultat("Detail") & vbCrLf & vbCrLf & SUIVI_SMS, vbInformation, TITRE_SMS
        Case "refuse", "echec", "incertain", "en_cours"
            MsgBox resultat("Detail") & vbCrLf & vbCrLf & SUIVI_SMS, vbExclamation, TITRE_SMS
        Case Else
            GoTo EnvoiNonConfirme
    End Select
    Exit Sub
ApercuImpossible:
    MsgBox "Aperçu indisponible ou incomplet. Vérifiez la connexion au service du cabinet et vos droits d'accès." & _
           vbCrLf & "Aucune demande d'envoi effectuée.", vbExclamation, TITRE_SMS
    Exit Sub
EnvoiNonConfirme:
    MsgBox "Demande non confirmée. Ne renvoyez pas le SMS avant vérification." & _
           vbCrLf & vbCrLf & SUIVI_SMS, vbExclamation, TITRE_SMS
End Sub

Private Function ConfirmerSms(ByVal apercu As Object) As Boolean
    Dim identite As String, historique As String, question As String, texte As String
    identite = apercu("Prenom") & " " & apercu("Nom") & " (" & apercu("DDN") & ")"
    If Len(CStr(apercu("Historique"))) > 0 Then
        historique = vbCrLf & vbCrLf & "Demandes récentes" & vbCrLf & apercu("Historique")
    End If
    If Len(CStr(apercu("Blocage"))) > 0 Then
        texte = identite & vbCrLf & vbCrLf & apercu("Detail") & historique
        Select Case CStr(apercu("Blocage"))
            Case "absent", "invalide"
                If MsgBox(texte & vbCrLf & vbCrLf & "Ouvrir la fiche patient pour corriger le portable ?", _
                          vbYesNo Or vbCritical Or vbDefaultButton2, TITRE_SMS) = vbYes Then
                    OuvrirFicheSms CStr(apercu("ID"))
                End If
            Case Else
                MsgBox texte, vbExclamation, TITRE_SMS
        End Select
        Exit Function
    End If

    If Len(CStr(apercu("Mobile"))) = 0 Or Len(CStr(apercu("Validation"))) = 0 Or _
       Len(CStr(apercu("Texte"))) = 0 Or Len(CStr(apercu("Expediteur"))) = 0 Then Err.Raise 5
    Select Case CStr(apercu("Mode"))
        Case "simulation"
            question = "SIMULATION - Aucun SMS ne sera envoyé." & vbCrLf & "Simuler cette demande ?"
        Case "essai"
            question = "ESSAI sur le mobile du cabinet - SMS réel et facturé." & vbCrLf & _
                       "Confirmez-vous l'envoi à ce numéro de test ?"
        Case "reel"
            question = "Le dossier est prêt et le patient accepte les SMS à ce numéro." & vbCrLf & _
                       "Confirmez-vous ces deux points et l'envoi réel du SMS ?"
        Case Else
            Err.Raise 5
    End Select
    texte = identite & vbCrLf & "Portable : " & apercu("Mobile") & vbCrLf & _
            "Expéditeur : " & apercu("Expediteur") & vbCrLf & vbCrLf & apercu("Texte") & _
            historique & vbCrLf & vbCrLf & question
    ' Refuser un aperçu tronqué par la limite de MsgBox.
    If Len(texte) > 1000 Then Err.Raise 5
    ConfirmerSms = (MsgBox(texte, vbYesNo Or vbQuestion Or vbDefaultButton2, TITRE_SMS) = vbYes)
End Function

Private Sub OuvrirFicheSms(ByVal id As String)
    Dim fiche As ufPatientEdit, patient As Object
    Set patient = modServiceNas.LireID("PATIENTS", id)
    Set fiche = New ufPatientEdit
    fiche.ChargerExistant patient
    fiche.Show vbModal
    Unload fiche
    ' Reprendre manuellement avec un nouvel aperçu après toute correction.
End Sub
