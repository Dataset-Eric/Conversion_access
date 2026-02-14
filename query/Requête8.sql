/* Requête : Requête8 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT a.dateTicket, b.nd, Sum(a.montant) AS total
FROM liquideBalanceHisto AS a INNER JOIN liquideBalance AS b ON a.codeOp=b.codeOp
GROUP BY a.dateTicket, b.nd
HAVING (((a.dateTicket)=#3/15/2017#) AND ((b.nd)=False));

