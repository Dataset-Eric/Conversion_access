/* Requête : Reouv05_Solde */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.id AS idTiers, Tiers.Ref, Tiers.Nom, Tiers.TypeTiers, Reouv03_Fusion.Facture, Reouv04_Fin.Paiement, IIf(IsNull([facture]),0,[facture]) AS Fact, IIf(IsNull([paiement]),0,[paiement]) AS Paiem, [Fact]-[Paiem] AS Solde
FROM (Tiers LEFT JOIN Reouv03_Fusion ON Tiers.id = Reouv03_Fusion.TiersId) LEFT JOIN Reouv04_Fin ON Tiers.id = Reouv04_Fin.Tiers;

