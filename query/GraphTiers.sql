/* Requête : GraphTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom], Sum([Lignes].[Total]) AS Total, [Date].[Debut], [Date].[Fin]
FROM [Date], Tiers INNER JOIN (Pieds INNER JOIN Lignes ON [Pieds].[id]=[Lignes].[IdPieds]) ON [Tiers].[id]=[Pieds].[TiersId]
WHERE ((([Pieds].[Date]) Between [debut] And [fin]))
GROUP BY [Tiers].[TypeTiers], [Tiers].[Ref], [Tiers].[Nom], [Date].[Debut], [Date].[Fin];

