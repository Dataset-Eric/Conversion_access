/* Requête : FactAuto_05 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [FactAutoTmp].[annee], [FactAutoTmp].[TypeTiers], [FactAutoTmp].[TiersId], [Tiers].[Ref], [Tiers].[Nom], [FactAutoTmp].[TotPay], [FactAutoTmp].[TotFact], [FactAutoTmp].[Solde], [FactAutoTmp].[FactAuto]
FROM FactAutoTmp INNER JOIN Tiers ON [FactAutoTmp].[TiersId]=[Tiers].[id]
WHERE (((Abs([solde]))>0.01))
ORDER BY [Tiers].[Ref];

