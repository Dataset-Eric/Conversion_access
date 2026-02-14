Attribute VB_Name = "CtrlCaisse"
Option Compare Database
Option Explicit

Enum ConstTypeCtrl
    TOUT = 1
    OFFIC = 2
End Enum

'exemple de requ�te param�tr�e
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



Public Function totalBal(ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String
    Dim CodeOp As String

    If typeCtrl = ConstTypeCtrl.OFFIC Then
        CodeOp = "REC_BAL"
    Else
        CodeOp = "REC_BAL_ND"
    End If

    ssql = "SELECT H.DateTicket, SUM(H.montant*L.signe) AS Total"
    ssql = ssql & " FROM LiquideBalance L INNER JOIN LiquideBalanceHisto H ON L.CodeOp = H.CodeOp"
    ssql = ssql & " WHERE l.codeOp like '" & CodeOp & "'"

    If typeCtrl = ConstTypeCtrl.OFFIC Then
        ssql = ssql & " and l.nd = false "
    End If

    ssql = ssql & " GROUP BY H.DateTicket"
    ssql = ssql & " HAVING H.dateticket = #" & Format(DateTicket, "MM/dd/yyyy") & "#"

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

Public Function ComptageTypePaiem(ByVal DateTicket As Date, ByVal TypePaiement As Integer) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = " SELECT Sum(Comptage.total) AS Total " & _
         " FROM TypeArgent INNER JOIN Comptage ON TypeArgent.CodeAg = Comptage.CodeTypePaiem " & _
         " WHERE Comptage.jrnl='caiss' " & _
         " AND Comptage.DateComptage=#" & Format(CDate(DateTicket), "yyyy/MM/dd") & "# " & _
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

Public Function ComptageHorsChequeRepas(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT Comptage.jrnl, Sum(Comptage.total) AS Total" & _
            " FROM Comptage " & _
            " WHERE Comptage.DateComptage=#" & Format(DateTicket, "yyyy/MM/dd") & "# AND Comptage.CodeTypePaiem Not Like 'chRep' " & _
            " GROUP BY Comptage.jrnl " & _
            " HAVING Comptage.jrnl='caiss';"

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
Public Function Virement(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal CodeVi As String) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT sum(d.Montant) AS total  " & _
            " FROM Tiers T inner join (paiemExt p inner join paiemDet d on p.id=d.idExt) on d.tiers = t.id " & _
            " WHERE P.idJou = '" & idJrnl & "' and p.dateExtrait=#" & Format(DateTicket, "MM/dd/yyyy") & "#" & _
            " AND T.ref='VI' and d.codeVi = '" & CodeVi & "'" & _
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

Public Function totalTermPaiem(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT H.DateTicket, l.nd , SUM(H.montant*L.signe) AS Total"
    ssql = ssql & " FROM LiquideBalance L INNER JOIN LiquideBalanceHisto H ON L.CodeOp = H.CodeOp"
    ssql = ssql & " WHERE (l.codeOp = 'BANC' OR l.codeOp = 'VISA')"
    ssql = ssql & " GROUP BY H.DateTicket, l.nd"
    ssql = ssql & " HAVING l.nd=false and H.dateticket = #" & Format(DateTicket, "MM/dd/yyyy") & "#"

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

Public Function totalFondCaisse(ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT jrnl, datecomptage, sum(Total) as tot" & _
             " FROM comptage" & _
             " WHERE jrnl = 'FC' and dateComptage = #" & Format(DateTicket, "MM/dd/yyyy") & "#" & _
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
Public Function SOLDEINI(ByVal IdJou As String, ByVal DateExtrait As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select si from paiemExt where idJou='" & IdJou & "' and dateExtrait=#" & Format(DateExtrait, "MM/dd/yyyy") & "#;"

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

Public Function BalanceCredit(ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select sum(montant)*(-1) as total from balanceCredit "
    ssql = ssql & " where dateTicket =#" & Format(DateTicket, "MM/dd/yyyy") & "#"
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

Public Function Mvt(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal typeCtrl As ConstTypeCtrl) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT sum(d.Montant) AS total  "
    ssql = ssql & " FROM Tiers T inner join (paiemExt p inner join paiemDet d on p.id=d.idExt) on d.tiers = t.id "
    ssql = ssql & " WHERE P.idJou = '" & idJrnl & "' and p.dateExtrait=#" & Format(DateTicket, "MM/dd/yyyy") & "#"
    ssql = ssql & " AND T.ref <> 'COMPTOIR' AND T.ref<>'VI' AND T.REF <> '-ECART' AND T.REF <>'+ECART' "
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

Public Function Comptage(ByVal idJrnl As String, ByVal DateTicket As Date) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select sum(total) as total from comptage where jrnl='" & idJrnl & "' and dateComptage=#" & Format(DateTicket, "MM/dd/yyyy") & "#;"

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            Comptage = Round(rst!Total, 2)
        Else
            Comptage = 0
        End If
    Else
        Comptage = 0
    End If

    rst.Close
    Set rst = Nothing

End Function


Public Function ecart(ByVal idJrnl As String, ByVal DateTicket As Date, ByVal codeTiers As String) As Double
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT PaiemExt.IdJou, PaiemExt.DateExtrait, Tiers.Ref, Sum(PaiemDet.Montant) AS total " & _
           " FROM Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id = PaiemDet.IdExt) ON Tiers.id = PaiemDet.Tiers " & _
           " GROUP BY PaiemExt.IdJou, PaiemExt.DateExtrait, Tiers.Ref " & _
           " HAVING PaiemExt.IdJou='" & idJrnl & "'" & _
           "   AND PaiemExt.DateExtrait=#" & Format(DateTicket, "MM/dd/yyyy") & "#" & _
           "   AND Tiers.Ref = '" & codeTiers & "';"

    'Debug.Print ssql

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            ecart = Round(rst!Total, 2)
        Else
            ecart = 0
        End If
    Else
        ecart = 0
    End If

    rst.Close
    Set rst = Nothing

End Function
