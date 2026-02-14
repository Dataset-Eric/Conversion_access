/* Requête : qryAchatsVentes */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.id, Pieds.Journal, Pieds.Piece, Pieds.TiersId, Tiers.Nom, Pieds.Type, Pieds.Date, Pieds.Echeance, Pieds.RefDoc, Pieds.Rem, Pieds.DateEnc, Pieds.Annee, Pieds.payé, Pieds.vcs
FROM Tiers INNER JOIN Pieds ON Tiers.id=Pieds.TiersId
ORDER BY Pieds.Piece;

