/* Requête : qryPaiement */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Paiem].[id], [Paiem].[Jou], [Jou].[JOURNAL], [Paiem].[Date], [Paiem].[NumExt], [Paiem].[TiersId], [Tiers].[Nom], [Paiem].[TypePaiem], [TypePaiem].[TypePaiement], [Paiem].[Piece], [Paiem].[Montant], [Tiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [Paiem].[Rem]
FROM TypeTiers INNER JOIN (TypePaiem INNER JOIN (Tiers INNER JOIN (Jou INNER JOIN Paiem ON [Jou].[CODEJ]=[Paiem].[Jou]) ON [Tiers].[id]=[Paiem].[TiersId]) ON [TypePaiem].[IdPaiem]=[Paiem].[TypePaiem]) ON [TypeTiers].[TypeTiers]=[Tiers].[TypeTiers];

