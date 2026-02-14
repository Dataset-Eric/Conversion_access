/* Requête : Total_Recettes */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(PaiemDet.Montant) AS Rec
FROM Param, Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers
WHERE (((Tiers.TypeTiers)="C") AND ((PaiemDet.Date)>=[DateDe] And (PaiemDet.Date)<=[DateA]));

