/* Requête : tmp_paim_Fact */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.id, Tiers.TypeTiers, Tiers.Ref, Tiers.Nom, Tmp_facture.Fact, [paiem]*-1 AS Paiement, 2007 AS année, [Fact]-[Paiement] AS solde
FROM (Tiers LEFT JOIN Tmp_facture ON Tiers.id = Tmp_facture.id) LEFT JOIN Tmp_paiem ON Tiers.id = Tmp_paiem.id
WHERE (((Tiers.TypeTiers)="F"));

