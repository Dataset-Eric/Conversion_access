/* Requête : Verif_annee_paiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemExt.annee, PaiemDet.Date, Jou.JOURNAL, PaiemDet.IdExt, PaiemDet.Tiers, Tiers.Nom, PaiemDet.Montant
FROM Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON Jou.CODEJ = PaiemExt.IdJou) INNER JOIN PaiemDet ON PaiemExt.Id = PaiemDet.IdExt) ON Tiers.id = PaiemDet.Tiers
WHERE (((PaiemExt.annee)<>Year([date])));

