/* Requête : Requête1 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT d.montant AS montant
FROM paiemExt AS e INNER JOIN paiemDet AS d ON e.id = d.idExt
WHERE e.idJou = 'CAISS' and [date]=#2014-04-05# and d.tiers =148;

