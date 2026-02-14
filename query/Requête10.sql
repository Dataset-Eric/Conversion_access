/* Requête : Requête10 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(Comptage.Total) AS SommeDeTotal
FROM Comptage
WHERE ((([Comptage].[jrnl])="FC"))
GROUP BY Comptage.DateComptage;

