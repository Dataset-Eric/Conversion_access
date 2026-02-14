/* Requête : LiqTermPaiement */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT LiquideBalanceHisto.DateTicket, LiquideBalanceHisto.CodeOp, LiquideBalance.Operation, LiquideBalance.Signe, LiquideBalanceHisto.Montant, [montant]*[liquideBalance]![signe] AS Total, LiquideBalance.Ordre, LiquideBalance.ND, IIf([nd]=False,[montant]*[signe],0) AS Total2
FROM LiquideBalance RIGHT JOIN LiquideBalanceHisto ON LiquideBalance.CodeOp=LiquideBalanceHisto.CodeOp
WHERE (((LiquideBalanceHisto.CodeOp) Not Like "REC*"))
ORDER BY LiquideBalanceHisto.DateTicket, LiquideBalance.Ordre;

