/* Requête : qryPaiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Jou.CODEJ, Jou.JOURNAL, Jou.DERNNUMJ, Jou.TYPEJ, Jou.TYPEPAIEM, Jou.SOLDEINI, PaiemExt.Extrait, PaiemExt.IdJou, PaiemDet.Date, PaiemDet.fact, PaiemDet.TypeTiers, PaiemDet.Tiers, PaiemDet.TypePaiem, TypePaiem.TypePaiement, PaiemDet.Rem, PaiemDet.Montant
FROM TypePaiem INNER JOIN (Tiers INNER JOIN ((Jou INNER JOIN PaiemExt ON Jou.CODEJ = PaiemExt.IdJou) INNER JOIN PaiemDet ON PaiemExt.Extrait = PaiemDet.Extrait) ON Tiers.id = PaiemDet.Tiers) ON TypePaiem.IdPaiem = PaiemDet.TypePaiem;

