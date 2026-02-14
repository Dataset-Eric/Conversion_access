/* Requête : TiersPaiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, Tiers.id, Tiers.Ref, Tiers.Nom, PaiemExt.IdJou, PaiemExt.Extrait AS piece, PaiemDet.Date, PaiemDet.Montant AS Total, PaiemExt.payé, Date.Debut, Date.Fin
FROM [Date], PaiemExt INNER JOIN (TypeTiers INNER JOIN (Tiers INNER JOIN PaiemDet ON Tiers.id=PaiemDet.Tiers) ON TypeTiers.TypeTiers=Tiers.TypeTiers) ON PaiemExt.Id=PaiemDet.IdExt
WHERE (((PaiemDet.Date)>=[debut] And (PaiemDet.Date)<=[fin]));

