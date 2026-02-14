/* Requête : TiersFact */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.id, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, Tiers.id AS idTiers, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece, Pieds.Date, Sum(Lignes.Total) AS Total
FROM [Date], TypeTiers INNER JOIN (Tiers INNER JOIN (Pieds INNER JOIN Lignes ON Pieds.id=Lignes.IdPieds) ON Tiers.id=Pieds.TiersId) ON TypeTiers.TypeTiers=Tiers.TypeTiers
WHERE (((Pieds.Date)>=[debut] And (Pieds.Date)<=[fin]))
GROUP BY Pieds.id, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, Tiers.id, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece, Pieds.Date;

