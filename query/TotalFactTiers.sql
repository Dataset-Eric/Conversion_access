/* Requête : TotalFactTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [Tiers].[Ref], [Tiers].[Nom], Sum(IIf(cat![RD]="D",[lignes]![Htva]*(-1),[lignes]![Htva])) AS Htva, Sum(IIf(cat![RD]="D",[lignes]![tva]*(-1),[lignes]![tva])) AS Tva, Sum(IIf(cat![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Total
FROM Param, TypeTiers INNER JOIN ((Tiers INNER JOIN Pieds ON [Tiers].[id]=[Pieds].[TiersId]) INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [TypeTiers].[TypeTiers]=[Tiers].[TypeTiers]
WHERE ((([Pieds].[Date])>=[param]![dateDe] 
And ([Pieds].[Date])<=[param]![DateA]) 
And (([Pieds].[Annee])=[param]![annee]))
GROUP BY [Tiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [Tiers].[Ref], [Tiers].[Nom];

