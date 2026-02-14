/* Requête : Reouv04_Fin */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Jou.TYPEJ, PaiemDet.Tiers, Sum(IIf([typetiers]<>"C",[Montant]*(-1),[montant])) AS Paiement, PaiemExt.annee
FROM Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON Jou.CODEJ=PaiemExt.IdJou) INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers
GROUP BY Jou.TYPEJ, PaiemDet.Tiers, PaiemExt.annee
HAVING (((Jou.TYPEJ)="F") And ((PaiemExt.annee)=forms!frmreouverture!anneeclot))
ORDER BY PaiemDet.Tiers;

