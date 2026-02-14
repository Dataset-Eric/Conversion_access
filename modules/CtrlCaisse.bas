Attribute VB_Name = "CtrlCaisse"
'=============================================================
' Module : CtrlCaisse
' Description : Fonctions de controle de caisse
'   - Calcul des totaux balance liquide, comptages, virements, ecarts
'   - Deux modes : TOUT (complet) ou OFFIC (officiel, hors non-declares)
' Dependances : Tables LiquideBalance, LiquideBalanceHisto, Comptage,
'               TypeArgent, PaiemExt, PaiemDet, Tiers, balanceCredit
'=============================================================
Option Compare Database
Option Explicit

' Type de controle : TOUT = controle complet, OFFIC = controle officiel (hors non-declares)
Enum ConstTypeCtrl
    TOUT = 1
    OFFIC = 2
End Enum

' Exemple de requete parametree (fonction de test/demonstration)
Function qrydef() As Double
    On Error GoTo erreur
    Dim qdf As QueryDef
    Dim rst As DAO.Recordset

    Set qdf = CurrentDb.QueryDefs("requ�te12")
    qdf.Parameters("[dateExt]").Value = "2014-05-08"
    qdf.Parameters("[jou]").Value = "Caiss"
    qdf.Parameters("[codeTiers]").Value = 57
    Set rst = qdf.OpenRecordset
    If Not rst.EOF Then
        If Not IsNull(rst!Montant) Then
            MsgBox rst!Montant
        End If
    End If
    Debug.Print qdf.SQL

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Set qdf = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function



' Calcule le total de la balance liquide pour une date
' En mode OFFIC, filtre sur REC_BAL (officiel) et exclut les non-declares (nd=false)
' En mode TOUT, utilise REC_BAL_ND (tout compris)
Public Function totalBal(ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String
    Dim CodeOp As String

    If typeCtrl = ConstTypeCtrl.OFFIC Then
        CodeOp = CODEOP_BAL_OFFICIEL
    Else
        CodeOp = CODEOP_BAL_COMPLET
    End If

    ssql = "SELECT H.DateTicket, SUM(H.montant*L.signe) AS Total"
    ssql = ssql & " FROM LiquideBalance L INNER JOIN LiquideBalanceHisto H ON L.CodeOp = H.CodeOp"
    ssql = ssql & " WHERE l.codeOp like '" & EchapperSQL(CodeOp) & "'"

    If typeCtrl = ConstTypeCtrl.OFFIC Then
        ssql = ssql & " and l.nd = false "
    End If

    ssql = ssql & " GROUP BY H.DateTicket"
    ssql = ssql & " HAVING H.dateticket = " & FormatDateSQL(DateTicket)

    Debug.Print ssql
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            totalBal = rst!Total
        Else
            totalBal = 0
        End If
    Else
        totalBal = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Retourne le total du comptage pour un type de paiement donne (especes, cheques, etc.) a une date
Public Function ComptageTypePaiem(ByVal DateTicket As Date, ByVal TypePaiement As Integer) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = " SELECT Sum(Comptage.total) AS Total " & _
         " FROM TypeArgent INNER JOIN Comptage ON TypeArgent.CodeAg = Comptage.CodeTypePaiem " & _
         " WHERE Comptage.jrnl='" & JOU_CAISSE & "' " & _
         " AND Comptage.DateComptage=" & FormatDateSQL(DateTicket) & " " & _
         " And TypeArgent.IdPaiement = " & TypePaiement

    'Debug.Print ssql

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            ComptageTypePaiem = rst!Total
        Else
            ComptageTypePaiem = 0
        End If
    Else
        ComptageTypePaiem = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Retourne le total du comptage caisse hors cheques-repas pour une date
Public Function ComptageHorsChequeRepas(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT Comptage.jrnl, Sum(Comptage.total) AS Total" & _
            " FROM Comptage " & _
            " WHERE Comptage.DateComptage=" & FormatDateSQL(DateTicket) & " AND Comptage.CodeTypePaiem Not Like '" & TYPEPAIEM_CHEQUE_REPAS & "' " & _
            " GROUP BY Comptage.jrnl " & _
            " HAVING Comptage.jrnl='" & JOU_CAISSE & "';"

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)
    'Debug.Print ssql

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            ComptageHorsChequeRepas = rst!Total
        Else
            ComptageHorsChequeRepas = 0
        End If
    Else
        ComptageHorsChequeRepas = 0
    End If

    rst.Close
    Set rst = Nothing

End Function
' Calcule le total des virements (tiers ref='VI') pour un journal, une date et un code virement
Public Function Virement(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal CodeVi As String) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT sum(d.Montant) AS total  " & _
            " FROM Tiers T inner join (paiemExt p inner join paiemDet d on p.id=d.idExt) on d.tiers = t.id " & _
            " WHERE P.idJou = '" & EchapperSQL(idJrnl) & "' and p.dateExtrait=" & FormatDateSQL(DateTicket) & _
            " AND T.ref='" & TIERS_VIREMENT & "' and d.codeVi = '" & EchapperSQL(CodeVi) & "'" & _
            " GROUP BY p.dateExtrait "

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)
    'Debug.Print ssql

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            Virement = rst!Total
        Else
            Virement = 0
        End If
    Else
        Virement = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Calcule le total des paiements par terminal (BANC + VISA) pour une date
Public Function totalTermPaiem(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT H.DateTicket, l.nd , SUM(H.montant*L.signe) AS Total"
    ssql = ssql & " FROM LiquideBalance L INNER JOIN LiquideBalanceHisto H ON L.CodeOp = H.CodeOp"
    ssql = ssql & " WHERE (l.codeOp = '" & CODEOP_BANCONTACT & "' OR l.codeOp = '" & CODEOP_VISA & "')"
    ssql = ssql & " GROUP BY H.DateTicket, l.nd"
    ssql = ssql & " HAVING l.nd=false and H.dateticket = " & FormatDateSQL(DateTicket)

    'Debug.Print ssql
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            totalTermPaiem = rst!Total
        Else
            totalTermPaiem = 0
        End If
    Else
        totalTermPaiem = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Calcule le total du fond de caisse (journal 'FC') pour une date
Public Function totalFondCaisse(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT jrnl, datecomptage, sum(Total) as tot" & _
             " FROM comptage" & _
             " WHERE jrnl = '" & JOU_FOND_CAISSE & "' and dateComptage = " & FormatDateSQL(DateTicket) & _
             " GROUP BY jrnl, datecomptage "

    'Debug.Print ssql
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)

    If Not rst.EOF Then
        If Not IsNull(rst!Tot) Then
            totalFondCaisse = rst!Tot
        Else
            totalFondCaisse = 0
        End If
    Else
        totalFondCaisse = 0
    End If

    rst.Close
    Set rst = Nothing

End Function
' Retourne le solde initial (SI) d'un extrait pour un journal et une date
Public Function SOLDEINI(ByVal IdJou As String, ByVal DateExtrait As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select si from paiemExt where idJou='" & EchapperSQL(IdJou) & "' and dateExtrait=" & FormatDateSQL(DateExtrait) & ";"

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!SI) Then
            SOLDEINI = rst!SI
        Else
            SOLDEINI = 0
        End If
    Else
        SOLDEINI = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Calcule le total de la balance credit (montant inverse) pour une date
' En mode OFFIC, exclut les non-declares
Public Function BalanceCredit(ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select sum(montant)*(-1) as total from balanceCredit "
    ssql = ssql & " where dateTicket =" & FormatDateSQL(DateTicket)
    If typeCtrl = OFFIC Then
        ssql = ssql & " and nd=false "
    End If
    ssql = ssql & " group by dateticket;"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            BalanceCredit = rst!Total
        Else
            BalanceCredit = 0
        End If
    Else
        BalanceCredit = 0
    End If

    rst.Close
    Set rst = Nothing
End Function

' Calcule le total des mouvements de paiement pour un journal et une date
' Exclut : COMPTOIR, VI (virements), -ECART et +ECART
' En mode OFFIC, exclut les non-declares
Public Function Mvt(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT sum(d.Montant) AS total  "
    ssql = ssql & " FROM Tiers T inner join (paiemExt p inner join paiemDet d on p.id=d.idExt) on d.tiers = t.id "
    ssql = ssql & " WHERE P.idJou = '" & EchapperSQL(idJrnl) & "' and p.dateExtrait=" & FormatDateSQL(DateTicket)
    ssql = ssql & " AND T.ref <> '" & TIERS_COMPTOIR & "' AND T.ref<>'" & TIERS_VIREMENT & "' AND T.REF <> '" & TIERS_ECART_NEG & "' AND T.REF <>'" & TIERS_ECART_POS & "' "
    If typeCtrl = ConstTypeCtrl.OFFIC Then
        ssql = ssql & " and d.nd=false "
    End If
    ssql = ssql & " GROUP BY p.dateExtrait; "
    Debug.Print ssql
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            Mvt = rst!Total
        Else
            Mvt = 0
        End If
    Else
        Mvt = 0
    End If

    rst.Close
    Set rst = Nothing

End Function

' Retourne le total du comptage physique pour un journal et une date (arrondi a 2 decimales)
Public Function Comptage(ByVal idJrnl As String, ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select sum(total) as total from comptage where jrnl='" & EchapperSQL(idJrnl) & "' and dateComptage=" & FormatDateSQL(DateTicket) & ";"

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            Comptage = Round(rst!Total, PRECISION_MONTANT)
        Else
            Comptage = 0
        End If
    Else
        Comptage = 0
    End If

    rst.Close
    Set rst = Nothing

End Function


' Calcule l'ecart de caisse pour un tiers specifique (ex: +ECART, -ECART) sur un journal et une date
Public Function ecart(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal codeTiers As String) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT PaiemExt.IdJou, PaiemExt.DateExtrait, Tiers.Ref, Sum(PaiemDet.Montant) AS total " & _
           " FROM Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id = PaiemDet.IdExt) ON Tiers.id = PaiemDet.Tiers " & _
           " GROUP BY PaiemExt.IdJou, PaiemExt.DateExtrait, Tiers.Ref " & _
           " HAVING PaiemExt.IdJou='" & EchapperSQL(idJrnl) & "'" & _
           "   AND PaiemExt.DateExtrait=" & FormatDateSQL(DateTicket) & _
           "   AND Tiers.Ref = '" & EchapperSQL(codeTiers) & "';"

    'Debug.Print ssql

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            ecart = Round(rst!Total, PRECISION_MONTANT)
        Else
            ecart = 0
        End If
    Else
        ecart = 0
    End If

    rst.Close
    Set rst = Nothing

End Function
