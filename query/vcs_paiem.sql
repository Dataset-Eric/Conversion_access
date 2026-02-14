/* Requête : vcs_paiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemDet.Tiers, PaiemDet.vcs, PaiemDet.Payé, Sum(Round([Montant],2))*-1 AS totPaiem
FROM PaiemDet
GROUP BY PaiemDet.Tiers, PaiemDet.vcs, PaiemDet.Payé
HAVING (((PaiemDet.vcs) Is Not Null));

