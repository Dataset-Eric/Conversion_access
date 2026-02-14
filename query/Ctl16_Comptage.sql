/* Requête : Ctl16_Comptage */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Comptage.ID, Comptage.jrnl, Comptage.DateComptage, TypePaiem.TypePaiement, Comptage.CodeTypePaiem, Comptage.Unite, Comptage.Qte, Comptage.Total, Comptage.Rem
FROM TypePaiem INNER JOIN (TypeArgent INNER JOIN Comptage ON TypeArgent.CodeAg = Comptage.CodeTypePaiem) ON TypePaiem.IdPaiem = TypeArgent.IdPaiement
WHERE (((Comptage.DateComptage)=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND ((Comptage.Total)<>0))
ORDER BY Comptage.ID;

