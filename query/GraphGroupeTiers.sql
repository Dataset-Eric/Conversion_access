/* Requête : GraphGroupeTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeTiers.Groupe, PaiemDet.Date, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Sum(PaiemDet.Montant) AS Total
FROM [Date], TypeTiers INNER JOIN ((Tiers INNER JOIN GroupeTiers ON Tiers.GroupeTiers=GroupeTiers.ID) INNER JOIN PaiemDet ON Tiers.id=PaiemDet.Tiers) ON TypeTiers.TypeTiers=Tiers.TypeTiers
WHERE (((PaiemDet.Date)>=[debut] And (PaiemDet.Date)<=[fin]))
GROUP BY TypeTiers.Groupe, PaiemDet.Date, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom;

