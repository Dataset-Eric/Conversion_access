/* Requête : ControleReserve */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemExt.IdJou, PaiemDet.id, PaiemDet.Date, PaiemDet.Tiers, Tiers.Ref, Tiers.Nom, TypePaiem.TypePaiement, PaiemDet.Rem, PaiemDet.Montant
FROM TypePaiem INNER JOIN (Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers) ON TypePaiem.IdPaiem=PaiemDet.TypePaiem
WHERE (((PaiemExt.IdJou)="RES") AND ((Tiers.Ref)<>"vi"<>"-ecart" And (Tiers.Ref)<>"+ecart"))
ORDER BY PaiemDet.id;

