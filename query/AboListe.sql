/* Requête : AboListe */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Abonnement.Id, Tiers.Ref, Tiers.Nom, Abonnement.Montant, Abonnement.Comment, Abonnement.DateDebut, Abonnement.DateFin, Abonnement.Occurrence
FROM Abonnement INNER JOIN Tiers ON Abonnement.IdTiers=Tiers.id
ORDER BY Tiers.Ref;

