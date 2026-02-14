/* Requête : Requête12 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PaiemExt.DateExtrait, PaiemExt.IdJou, PaiemDet.Tiers, Sum(PaiemDet.montant) AS Montant
FROM PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt
GROUP BY PaiemExt.DateExtrait, PaiemExt.IdJou, PaiemDet.Tiers
HAVING (((PaiemExt.DateExtrait)=[dateExt]) AND ((PaiemExt.IdJou)=[jou]) AND ((PaiemDet.Tiers)=[codeTiers]));

