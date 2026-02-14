/* Requête : HistoTiers2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [HistoTiers].[TypeTiers], [HistoTiers].[TiersId], [TypeTiers].[LibTypeTiers], [HistoTiers].[Ref], [HistoTiers].[Nom], [HistoTiers].[Date], [HistoTiers].[Journal], [HistoTiers].[Piece], [HistoTiers].[fact], [HistoTiers].[paiem], [HistoTiers].[payé], [HistoTiers].[annee], [HistoTiers].[rem], [HistoTiers].[vcs]
FROM Param, HistoTiers INNER JOIN TypeTiers ON [HistoTiers].[TypeTiers]=[TypeTiers].[TypeTiers]
WHERE ((([HistoTiers].[Date])>=[datede] And ([HistoTiers].[Date])<=[dateA]))
ORDER BY [HistoTiers].[TypeTiers], [HistoTiers].[Ref], [HistoTiers].[Date];

