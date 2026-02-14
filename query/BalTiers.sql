/* Requête : BalTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [TypeTiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [Tiers].[Ref], [Tiers].[Nom], Sum(IIf(cat!RD="D",[lignes]![htva]*(-1),[lignes]![htva])) AS Htva, Sum(IIf(cat![RD]="D",[lignes]![Tva]*(-1),
[lignes]![tva])) AS tva, Sum(IIf(cat![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS total, [Param].[DateDe], [Param].[DateA], [Param].[Annee]
FROM Param, TypeTiers INNER JOIN (TypeCat INNER JOIN ((Tiers INNER JOIN Pieds ON [Tiers].[id]=[Pieds].[TiersId]) INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [TypeCat].[idType]=[Cat].[TypeCat]) ON [TypeTiers].[TypeTiers]=[Tiers].[TypeTiers]
WHERE ((([Cat].[Cpte]) Not Like "99*") 
And (([Pieds].[Date])>=[DateDe] 
And ([Pieds].[Date])<=[DateA]) 
And (([Pieds].[Annee])=[param]![annee]))
GROUP BY [TypeTiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [Tiers].[Ref], [Tiers].[Nom], [Param].[DateDe], [Param].[DateA], [Param].[Annee];

