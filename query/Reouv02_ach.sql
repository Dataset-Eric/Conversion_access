/* Requête : Reouv02_ach */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Jou.TYPEJ, Pieds.TiersId, Sum(Lignes.Total) AS Facture
FROM (Jou INNER JOIN Pieds ON Jou.CODEJ = Pieds.Journal) INNER JOIN Lignes ON Pieds.id = Lignes.IdPieds
WHERE (((Pieds.Annee)=[Forms]![frmreouverture]![anneeclot]))
GROUP BY Jou.TYPEJ, Pieds.TiersId
HAVING (((Jou.TYPEJ)="A"));

