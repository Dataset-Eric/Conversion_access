/* Requête : BalAgee_3_fusion */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT TiersId,Journal, numDoc, Date, Echeance, Annee,payé, montant, Rem
FROM BalAgee_1_Fact
UNION SELECT TiersId,Journal, numDoc, Date, Echeance, Annee,payé, montant, Rem
FROM BalAgee_2_Paiem;

