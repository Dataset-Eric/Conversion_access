/* Requête : HistTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.TypeTiers, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece, Pieds.Type, Pieds.Date, Pieds.Echeance, Pieds.RefDoc, Pieds.Rem, Lignes.Cat, Cat.Cpte, Cat.NomCat, Lignes.Taux, Lignes.Htva, Cat.RD, Lignes.Total, Lignes.Rem
FROM (Tiers INNER JOIN Pieds ON Tiers.id=Pieds.TiersId) INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds;

