/* Requête : BalanceAjout */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO LiquideBalanceHisto ( DateTicket, CodeOp, Montant )
SELECT [Formulaires]![frmLiqBal]![FrmLiqBalJour]![dateTicket] AS [date], LiquideBalance.CodeOp, 0 AS Montant
FROM LiquideBalance
WHERE ((([Formulaires]![frmLiqBal]![FrmLiqBalJour]![dateTicket])=[Formulaires]![frmLiqBal]![FrmLiqBalJour]![dateTicket]) AND ((LiquideBalance.CodeOp) Like "*BAL*"))
ORDER BY LiquideBalance.Ordre;

