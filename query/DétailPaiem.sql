/* Requête : DétailPaiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [PaiemDet].[id], [Jou].[CODEJ] AS Jou, [Jou].[JOURNAL], [PaiemExt].[Extrait] AS NumExt, [PaiemExt].[SI], [PaiemDet].[Date], [PaiemDet].[fact] AS Piece, [PaiemDet].[Tiers] AS TiersId, [Tiers].[Nom], [PaiemDet].[Rem], [PaiemDet].[TypePaiem], [TypePaiem].[TypePaiement], [PaiemDet].[Montant], [Jou].[SOLDEINI], [Tiers].[TypeTiers], [PaiemExt].[annee]
FROM Param, TypePaiem INNER JOIN (Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON [Jou].[CODEJ]=[PaiemExt].[IdJou]) INNER JOIN PaiemDet ON [PaiemExt].[Id]=[PaiemDet].[IdExt]) ON [Tiers].[id]=[PaiemDet].[Tiers]) ON [TypePaiem].[IdPaiem]=[PaiemDet].[TypePaiem]
WHERE ((([PaiemDet].[Date])>=[param]![datede] And ([PaiemDet].[Date])<=[param]![datea]))
ORDER BY [PaiemExt].[Extrait], [PaiemDet].[Date];

