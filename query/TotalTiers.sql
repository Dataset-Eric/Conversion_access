/* Requête : TotalTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.id AS Tiersid, Tiers.TypeTiers AS TTiers, TypeTiers.LibTypeTiers, Tiers.Ref, Tiers.Nom, TotalFactTiers.Total, TotalPaiemTiers.Paiem, IIf([total] Is Null,0,[total]) AS T, IIf([paiem] Is Null,0,[paiem]) AS P, [T]-[P] AS Solde
FROM TypeTiers RIGHT JOIN ((Tiers LEFT JOIN TotalPaiemTiers ON Tiers.Ref=TotalPaiemTiers.Ref) LEFT JOIN TotalFactTiers ON Tiers.Ref=TotalFactTiers.Ref) ON TypeTiers.TypeTiers=Tiers.TypeTiers;

