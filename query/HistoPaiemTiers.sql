/* Requête : HistoPaiemTiers */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.TypeTiers, PaiemDet.Tiers AS TiersId, Tiers.Ref, Tiers.Nom, PaiemExt.IdJou AS Journal, PaiemExt.Extrait AS piece, PaiemDet.Date, PaiemDet.Payé, 0/100 AS Fact, Sum(PaiemDet.Montant) AS Paiem, PaiemExt.annee, PaiemDet.Rem, PaiemDet.VCS
FROM Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers
GROUP BY Tiers.TypeTiers, PaiemDet.Tiers, Tiers.Ref, Tiers.Nom, PaiemExt.IdJou, PaiemExt.Extrait, PaiemDet.Date, PaiemDet.Payé, 0/100, PaiemExt.annee, PaiemDet.Rem, PaiemDet.VCS
HAVING (((Sum(PaiemDet.Montant))<>0))
ORDER BY Tiers.TypeTiers, Tiers.Nom, PaiemExt.IdJou;

