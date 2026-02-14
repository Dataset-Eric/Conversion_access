/* Requête : BalAgee_5_Croisé */
/* Type    : CROSSTAB */
/* ---------------------------------------- */

TRANSFORM Sum(Round([balAgee_4_filtre]![montant],2)) AS montant
SELECT BalAgee_4_filtre.TypeTiers, BalAgee_4_filtre.LibTypeTiers, BalAgee_4_filtre.TiersId, BalAgee_4_filtre.Ref, BalAgee_4_filtre.Nom, BalAgee_4_filtre.Echeance, BalAgee_4_filtre.Date, BalAgee_4_filtre.Journal, BalAgee_4_filtre.numDoc, BalAgee_4_filtre.payé, BalAgee_4_filtre.Rem
FROM BalAgee_4_filtre
GROUP BY BalAgee_4_filtre.TypeTiers, BalAgee_4_filtre.LibTypeTiers, BalAgee_4_filtre.TiersId, BalAgee_4_filtre.Ref, BalAgee_4_filtre.Nom, BalAgee_4_filtre.Echeance, BalAgee_4_filtre.Date, BalAgee_4_filtre.Journal, BalAgee_4_filtre.numDoc, BalAgee_4_filtre.payé, BalAgee_4_filtre.Rem
ORDER BY BalAgee_4_filtre.TypeTiers, BalAgee_4_filtre.Ref, BalAgee_4_filtre.Echeance
PIVOT BalAgee_4_filtre.Tr In ("T0","T1","T2","T3","T4","T5","T6","T7","T8");

