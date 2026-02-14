/* Requête : PaiemTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom], [Cat].[RD], Sum(IIf([RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Total
FROM Tiers LEFT JOIN (Pieds LEFT JOIN (Cat RIGHT JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [Tiers].[id]=[Pieds].[TiersId]
WHERE ((([Lignes].[Total])<>0))
GROUP BY [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom], [Cat].[RD];

