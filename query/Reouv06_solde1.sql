/* Requête : Reouv06_solde1 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Reouv05_Solde.idTiers, Reouv05_Solde.Ref, Reouv05_Solde.Nom, Reouv05_Solde.TypeTiers, Reouv05_Solde.Facture, Reouv05_Solde.Paiement, Reouv05_Solde.Fact, Reouv05_Solde.Paiem, Reouv05_Solde.Solde
FROM Reouv05_Solde
WHERE (((Reouv05_Solde.Solde)<>0));

