/* Requête : aboQry2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT AboTmp.ID, AboTmp.Tiers, Tiers.Ref, Tiers.Nom, AboTmp.Date, AboTmp.Montant, AboTmp.Ignorer
FROM AboTmp INNER JOIN Tiers ON AboTmp.Tiers=Tiers.id
WHERE (((AboTmp.Date)>=forms!abotmp2!date1 And (AboTmp.Date)<=forms!abotmp2!date2) And ((AboTmp.Ignorer)=False))
ORDER BY AboTmp.Date;

