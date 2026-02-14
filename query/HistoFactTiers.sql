/* Requête : HistoFactTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.TypeTiers, Pieds.TiersId, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece, Pieds.Date, Pieds.payé, Sum(IIf([rd]="D",[lignes]![Total]*-1,[lignes]![total])) AS Fact, 0/100 AS Paiem, Pieds.Annee, Pieds.Rem, Pieds.vcs
FROM (Tiers INNER JOIN Pieds ON Tiers.id=Pieds.TiersId) INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds
GROUP BY Tiers.TypeTiers, Pieds.TiersId, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece, Pieds.Date, Pieds.payé, 0/100, Pieds.Annee, Pieds.Rem, Pieds.vcs
ORDER BY Tiers.TypeTiers, Tiers.Ref;

