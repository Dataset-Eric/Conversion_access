/* Requête : Qry02PaiemMens */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT "Paiement" AS FP, Tiers.TypeTiers, PaiemDet.Tiers AS TiersId, Tiers.Ref, Tiers.Nom, PaiemExt.IdJou AS journal, PaiemExt.Extrait AS Doc, PaiemDet.Date, datecalc([date],[annee]) AS Ech, [paiemExt]![annee] AS Annee, IIf([tiers]![typeTiers]='C',[Montant]*(-1),[Montant]) AS Total
FROM (Tiers INNER JOIN (PaiemExt INNER JOIN Param ON PaiemExt.annee = Param.Annee) ON Tiers.TypeTiers = Param.TypeTiers) INNER JOIN PaiemDet ON (Tiers.id = PaiemDet.Tiers) AND (PaiemExt.Id = PaiemDet.IdExt)
ORDER BY Tiers.TypeTiers, PaiemDet.Tiers;

