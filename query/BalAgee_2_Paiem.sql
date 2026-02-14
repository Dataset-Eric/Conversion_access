/* Requête : BalAgee_2_Paiem */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemDet.Tiers AS TiersId, PaiemExt.IdJou AS journal, PaiemExt.Extrait AS NumDoc, PaiemDet.Date, PaiemDet.Date AS Echeance, PaiemExt.annee, PaiemDet.Payé, PaiemDet.Montant, PaiemDet.Rem
FROM PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id = PaiemDet.IdExt;

