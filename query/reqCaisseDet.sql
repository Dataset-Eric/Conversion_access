/* Requête : reqCaisseDet */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [PaiemExt].[annee], [Jou].[JOURNAL], [TypeTiers].[LibTypeTiers], [TypePaiem].[TypePaiement], [Tiers].[Nom], [PaiemExt].[Extrait], [PaiemExt].[SI], [PaiemDet].[Date], [PaiemDet].[fact], [PaiemDet].[Rem], [PaiemDet].[Montant]
FROM TypePaiem INNER JOIN ((Jou INNER JOIN PaiemExt ON [Jou].[CODEJ]=[PaiemExt].[IdJou]) INNER JOIN (TypeTiers INNER JOIN (PaiemDet INNER JOIN Tiers ON [PaiemDet].[Tiers]=[Tiers].[id]) ON [TypeTiers].[TypeTiers]=[Tiers].[TypeTiers]) ON [PaiemExt].[Id]=[PaiemDet].[IdExt]) ON [TypePaiem].[IdPaiem]=[PaiemDet].[TypePaiem]
WHERE ((([PaiemDet].[Date])>=[forms]![frmdatecaisse]![txtdebut] And ([PaiemDet].[Date])<=[forms]![frmdatecaisse]![txtfin]) And (([Jou].[TYPEFIN])="C"));

