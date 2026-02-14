/* Requête : LiqBalCalcTot */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT LiqBalCalcule.DateTicket, Sum(LiqBalCalcule.Total) AS TotBal
FROM LiqBalCalcule
GROUP BY LiqBalCalcule.DateTicket;

