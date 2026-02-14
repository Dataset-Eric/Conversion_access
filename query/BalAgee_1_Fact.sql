/* Requête : BalAgee_1_Fact */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.TiersId, Pieds.Journal, Pieds.Piece AS numDoc, Pieds.Date, Pieds.Echeance, Pieds.Annee, Pieds.payé, Sum(Lignes.Total) AS montant, Pieds.Rem
FROM Pieds INNER JOIN Lignes ON Pieds.id = Lignes.IdPieds
GROUP BY Pieds.TiersId, Pieds.Journal, Pieds.Piece, Pieds.Date, Pieds.Echeance, Pieds.Annee, Pieds.payé, Pieds.Rem;

