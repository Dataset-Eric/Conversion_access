/* Requête : LiqBalCalcule */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT LiquideBalanceHisto.DateTicket, LiquideBalanceHisto.CodeOp, LiquideBalance.Operation, LiquideBalance.Signe, LiquideBalanceHisto.Montant, LiquideBalance.Ordre, LiquideBalance.ND, [montant]*[liquideBalance]![signe] AS Total, IIf([nd]=False,[montant]*[signe],0) AS Total2
FROM LiquideBalance RIGHT JOIN LiquideBalanceHisto ON LiquideBalance.CodeOp=LiquideBalanceHisto.CodeOp
WHERE (((LiquideBalanceHisto.CodeOp) Like "*BAL*"))
ORDER BY LiquideBalanceHisto.DateTicket, LiquideBalance.Ordre;

