/* Requête : Requete14 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.Ref, Lignes.Total AS CA, Pieds.id, Pieds.Journal, Pieds.Piece, Pieds.TiersId, Pieds.Type, Pieds.Date, Pieds.Echeance, Pieds.RefDoc, Pieds.Rem, Pieds.DateEnc, Pieds.Annee, Pieds.payé, Pieds.ouv, Pieds.vcs, Lignes.Id, Lignes.IdPieds, Lignes.Cat, Lignes.Taux, Lignes.Htva, Lignes.Tva, Lignes.Total, Lignes.Rem, Lignes.flag
FROM Param, (Pieds INNER JOIN Tiers ON Pieds.TiersId = Tiers.id) INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON Pieds.id = Lignes.IdPieds
WHERE (((Tiers.Ref)="paper") AND ((Pieds.Date)>=[datede] And (Pieds.Date)<=[dateA]) AND ((Cat.Cpte) Like "70*"))
ORDER BY Tiers.Ref;

