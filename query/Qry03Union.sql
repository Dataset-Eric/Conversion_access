/* Requête : Qry03Union */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT FP, TypeTiers,TiersId, ref, Nom, Journal,doc,  Ech, Annee,Total
FROM Qry01FactMens
UNION SELECT FP, TypeTiers,TiersId, ref, Nom, Journal,doc,  Ech, Annee,Total
FROM qry02PaiemMens;

