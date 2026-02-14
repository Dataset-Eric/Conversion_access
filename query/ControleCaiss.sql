/* Requête : ControleCaiss */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemExt.IdJou, PaiemDet.id, PaiemDet.Date, PaiemDet.Tiers, Tiers.Ref, Tiers.Nom, TypePaiem.TypePaiement, PaiemDet.Rem, PaiemDet.Montant AS mont, PaiemExt.SI, PaiemDet.ND, IIf([nd]=False,[montant],0) AS mont2
FROM TypePaiem INNER JOIN (Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers) ON TypePaiem.IdPaiem=PaiemDet.TypePaiem
WHERE (((PaiemExt.IdJou)="CAISS") AND ((Tiers.Ref)<>"COMPTOIR" And (Tiers.Ref)<>"VI" And (Tiers.Ref)<>"-ecart" And (Tiers.Ref)<>"+ecart"))
ORDER BY PaiemDet.id;

