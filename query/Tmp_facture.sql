/* Requête : Tmp_facture */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.id, Tiers.Ref, Tiers.Nom, Pieds.Journal, Sum(Lignes.total) AS Fact
FROM (Tiers INNER JOIN Pieds ON Tiers.id = Pieds.TiersId) INNER JOIN Lignes ON Pieds.id = Lignes.IdPieds
WHERE (((Pieds.Date)>=#1/1/2007# And (Pieds.Date)<=#12/31/2007#))
GROUP BY Tiers.id, Tiers.Ref, Tiers.Nom, Pieds.Journal
HAVING (((Pieds.Journal)="ach"))
ORDER BY Tiers.id;

