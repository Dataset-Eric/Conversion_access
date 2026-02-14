/* Requête : FactAuto_03 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [FactAuto_01].[annee], [FactAuto_01].[TypeTiers], [FactAuto_01].[Tiers] AS TiersId, [FactAuto_01].[TotPayé], [FactAuto_02].[TotFacturé]
FROM FactAuto_01 LEFT JOIN FactAuto_02 ON [FactAuto_01].[Tiers]=[FactAuto_02].[Tiers];

