/* Requête : Tmp_paiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Tiers.id, Tiers.Ref, Tiers.Nom, Sum(PaiemDet.Montant) AS Paiem
FROM Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON Jou.CODEJ=PaiemExt.IdJou) INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers
WHERE (((PaiemDet.Date)>=#1/1/2007# And (PaiemDet.Date)<=#12/31/2007#))
GROUP BY Tiers.id, Tiers.Ref, Tiers.Nom
ORDER BY Tiers.id;

