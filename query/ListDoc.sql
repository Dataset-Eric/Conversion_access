/* Requête : ListDoc */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.id, Pieds.Journal, Pieds.Piece, Pieds.TiersId, Tiers.Nom, Pieds.Date, Pieds.Echeance
FROM Tiers INNER JOIN Pieds ON Tiers.id = Pieds.TiersId
ORDER BY Pieds.Journal, Pieds.Piece;

