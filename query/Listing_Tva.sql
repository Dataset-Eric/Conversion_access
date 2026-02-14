/* Requête : Listing_Tva */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[Ref], [Tiers].[Nom], [Tiers].[TypeTiers], [Tiers].[Adresse], [Tiers].[cp], [Tiers].[ville], [Tiers].[Tva], [Tiers].[Pays], Sum([PiedsV].[TotHtva]) AS TotHtva, Sum([PiedsV].[TotTva]) AS TotTva, Sum([PiedsV].[TotTvac]) AS TotTvac, [Date].[Debut], [Date].[Fin]
FROM [Date], Tiers INNER JOIN PiedsV ON [Tiers].[id]=[PiedsV].[IdCli]
WHERE ((([PiedsV].[Date])>=[debut] And ([PiedsV].[Date])<=[fin]))
GROUP BY [Tiers].[Ref], [Tiers].[Nom], [Tiers].[TypeTiers], [Tiers].[Adresse], [Tiers].[cp], [Tiers].[ville], [Tiers].[Tva], [Tiers].[Pays], [Date].[Debut], [Date].[Fin]
HAVING (((Tiers.TypeTiers)="c") AND ((Tiers.Tva) Is Not Null))
ORDER BY [Tiers].[Nom];

