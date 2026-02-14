/* Requête : qryVentesCredits */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT BalanceCredit.DateTicket, BalanceCredit.TiersId, Tiers.Ref, Tiers.Nom, Tiers.TypeTiers, BalanceCredit.Montant, BalanceCredit.Rem, BalanceCredit.ND, IIf([nd]=False,[montant],0) AS Montant2
FROM Tiers INNER JOIN BalanceCredit ON Tiers.id=BalanceCredit.TiersId;

