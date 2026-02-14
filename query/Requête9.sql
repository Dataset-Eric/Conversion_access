/* Requête : Requête9 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT H.DateTicket, L.nd, Sum(H.montant*L.signe) AS Total
FROM LiquideBalance AS L INNER JOIN LiquideBalanceHisto AS H ON L.CodeOp=H.CodeOp
WHERE (((L.codeOp)='BANC' Or (L.codeOp)='VISA'))
GROUP BY H.DateTicket, L.nd
HAVING (((H.DateTicket)=#3/17/2015#) AND ((L.nd)=False));

