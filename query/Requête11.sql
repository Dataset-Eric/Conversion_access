/* Requête : Requête11 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT comptage.jrnl AS Expr1, comptage.datecomptage AS Expr2, Sum(comptage.Total) AS tot
FROM comptage
WHERE (((comptage.jrnl)='FC') And ((comptage.dateComptage)=#3/17/2015#))
GROUP BY comptage.jrnl, comptage.datecomptage;

