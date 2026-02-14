/* Requête : Copie de Reouv01_ven test */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Jou.TYPEJ, Pieds.Journal, Pieds.Piece, Pieds.TiersId, Lignes.Cat, Lignes.Total AS Facture
FROM (Jou INNER JOIN Pieds ON Jou.CODEJ = Pieds.Journal) INNER JOIN Lignes ON Pieds.id = Lignes.IdPieds
WHERE (((Pieds.TiersId)=90) And ((Pieds.Annee)=Forms!frmreouverture!anneeclot));

