/* Requête : qrytemp */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Jou.TYPEJ, PaiemExt.Extrait, Jou.JOURNAL, PaiemDet.Tiers, IIf([typetiers]<>"C",[Montant]*(-1),[montant]) AS Paiement, PaiemDet.Date, PaiemExt.annee
FROM Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON Jou.CODEJ = PaiemExt.IdJou) INNER JOIN PaiemDet ON PaiemExt.Id = PaiemDet.IdExt) ON Tiers.id = PaiemDet.Tiers
WHERE (((Jou.TYPEJ)="F") And ((PaiemExt.annee)=forms!frmreouverture!anneeclot))
ORDER BY PaiemDet.Tiers;

