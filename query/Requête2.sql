/* Requête : Requête2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT d.montant AS montant, e.idJou, d.[date], d.tiers
FROM paiemExt AS e INNER JOIN paiemDet AS d ON e.id=d.idExt
WHERE (((e.idJou)='CAISS') AND ((d.tiers)=148));

