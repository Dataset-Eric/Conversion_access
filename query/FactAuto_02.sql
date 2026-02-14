/* Requête : FactAuto_02 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Pieds].[TiersId] AS Tiers, [Tiers].[TypeTiers], Sum([Lignes].[Total]) AS TotFacturé
FROM (Pieds INNER JOIN Tiers ON [Pieds].[TiersId]=[Tiers].[id]) INNER JOIN Lignes ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[payé])=False) And (([Pieds].[Date])>=[forms]![frmParamFactAuto]![datedebut] And ([Pieds].[Date])<=[forms]![frmParamFactAuto]![datefin]))
GROUP BY [Pieds].[TiersId], [Tiers].[TypeTiers]
HAVING (((Tiers.TypeTiers)=[forms]![frmParamFactAuto]![TypeTiers]));

