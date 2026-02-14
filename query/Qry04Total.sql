/* Requête : Qry04Total */
/* Type    : CROSSTAB */
/* ---------------------------------------- */

TRANSFORM Sum(Qry03Union.Total) AS Tot
SELECT Qry03Union.TypeTiers, Qry03Union.TiersId, Qry03Union.ref, Qry03Union.Nom, Qry03Union.FP
FROM Qry03Union
GROUP BY Qry03Union.TypeTiers, Qry03Union.TiersId, Qry03Union.ref, Qry03Union.Nom, Qry03Union.FP
PIVOT Month([Ech]) In (1,2,3,4,5,6,7,8,9,10,11,12,13);

