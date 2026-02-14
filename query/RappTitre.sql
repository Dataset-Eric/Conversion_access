/* Requête : RappTitre */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Lignes].[Cat], [Tiers].[Ref], [Tiers].[Nom], Sum([Lignes].[Total]) AS SommeDeTotal
FROM [Date], Tiers INNER JOIN (Pieds INNER JOIN Lignes ON [Pieds].[id]=[Lignes].[IdPieds]) ON [Tiers].[id]=[Pieds].[TiersId]
WHERE ((([Pieds].[Date])>=[Debut] And ([Pieds].[Date])<=[Fin]))
GROUP BY [Lignes].[Cat], [Tiers].[Ref], [Tiers].[Nom];

