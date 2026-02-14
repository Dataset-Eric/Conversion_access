/* Requête : Qry01FactMens */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT "Facture" AS FP, Tiers.TypeTiers, Pieds.TiersId, Tiers.Ref, Tiers.Nom, Pieds.Journal, Pieds.Piece AS Doc, Pieds.Date, Pieds.Echeance, datecalc([echeance],[annee]) AS Ech, [pieds]![Annee] AS Annee, Lignes.Total
FROM ((Pieds INNER JOIN Tiers ON Pieds.TiersId=Tiers.id) INNER JOIN Param ON (Tiers.TypeTiers=Param.TypeTiers) AND (Pieds.Annee=Param.Annee)) INNER JOIN Lignes ON Pieds.id=Lignes.IdPieds
ORDER BY Pieds.TiersId;

