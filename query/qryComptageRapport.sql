/* Requête : qryComptageRapport */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Comptage.DateComptage, Comptage.jrnl, TypeArgent.Ordre, Comptage.ID, Comptage.CodeTypePaiem, TypeArgent.DescAg, Comptage.Unite, Comptage.Qte, Comptage.Total, Comptage.Rem
FROM TypeArgent INNER JOIN Comptage ON TypeArgent.CodeAg=Comptage.CodeTypePaiem
WHERE (((Comptage.DateComptage)=Formulaires!frmLiqBal!FrmLiqBalJour.Form!DateTicket) And ((Comptage.Qte)<>0))
ORDER BY Comptage.DateComptage, Comptage.jrnl, TypeArgent.Ordre;

