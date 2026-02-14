/* Requête : qryTotalHorsTva */
/* Type    : CROSSTAB */
/* ---------------------------------------- */

TRANSFORM Sum(LignesV.TotalHtva) AS SommeDeTotalHtva
SELECT LignesV.IdVente
FROM LignesV INNER JOIN Tva ON LignesV.TauxTva = Tva.Taux
GROUP BY LignesV.IdVente
PIVOT Tva.Code IN (1, 2, 3, 4, 5);

