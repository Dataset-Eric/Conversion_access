/* Requête : FactAuto_04 */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO FactAutoTmp ( annee, TypeTiers, TiersId, TotPay, TotFact, Solde, FactAuto )
SELECT [FactAuto_03].[annee] AS Expr1, [FactAuto_03].[TypeTiers] AS Expr2, [FactAuto_03].[TiersId] AS Expr3, [TotPayé]*(-1) AS TotPay, IIf(IsNull([TotFacturé]),0,[TotFacturé]) AS TotFact, [TotPay]-[TotFact] AS Solde, 0 AS FactAuto
FROM FactAuto_03;

