/* Requête : Listing_tva2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.Journal, Tiers.Ref, Tiers.Nom, Pieds.Date, Pieds.Piece, Tiers.TypeTiers, Tiers.Tva, Date.Debut, Date.Fin, Lignes.Htva AS Htva, Lignes.Tva AS Tva1, Lignes.Total AS Total, Pieds.Rem
FROM [Date], (Tiers INNER JOIN Pieds ON Tiers.id=Pieds.TiersId) INNER JOIN Lignes ON Pieds.id=Lignes.IdPieds
WHERE (((Pieds.Journal)="FVEN") And ((Tiers.TypeTiers)="c") And ((Tiers.Tva) Is Not Null) And ((Pieds.Date)>=[debut] And (Pieds.Date)<=[fin]))
ORDER BY Tiers.Nom;

