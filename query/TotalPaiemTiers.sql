/* Requête : TotalPaiemTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom], Sum([PaiemDet].[Montant]) AS Paiem
FROM Param, Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON [PaiemExt].[Id]=[PaiemDet].[IdExt]) ON [Tiers].[id]=[PaiemDet].[Tiers]
WHERE ((([PaiemDet].[Montant])<>0) And (([PaiemDet].[Date])>=[param]![datede] And ([PaiemDet].[Date])<=[param]![datea]) And (([PaiemExt].[annee])=[param]![annee]))
GROUP BY [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom];

