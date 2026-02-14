/* Requête : RappGroupeTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Sum(PaiemDet.Montant) AS Total, Total_Recettes.Rec, Sum([Montant])/[Rec] AS p, Date.Debut, Date.Fin
FROM [Date], Total_Recettes, TypeTiers INNER JOIN ((Tiers INNER JOIN GroupeTiers ON Tiers.GroupeTiers=GroupeTiers.ID) INNER JOIN PaiemDet ON Tiers.id=PaiemDet.Tiers) ON TypeTiers.TypeTiers=Tiers.TypeTiers
WHERE (((PaiemDet.Date)>=[debut] And (PaiemDet.Date)<=[fin]))
GROUP BY TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Total_Recettes.Rec, Date.Debut, Date.Fin;

