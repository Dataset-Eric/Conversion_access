/* Requête : Vcs_Fact */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Pieds.TiersId, Pieds.vcs, Pieds.payé, Sum(Round([Total],2)) AS TotFact
FROM Pieds INNER JOIN Lignes ON Pieds.id = Lignes.IdPieds
GROUP BY Pieds.TiersId, Pieds.vcs, Pieds.payé
HAVING (((Pieds.vcs) Is Not Null))
ORDER BY Pieds.TiersId, Pieds.vcs;

