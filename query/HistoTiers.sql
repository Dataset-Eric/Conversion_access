/* Requête : HistoTiers */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT TypeTiers, TiersId,Ref, Nom, Journal, Piece,Date, fact,paiem,payé,annee,rem,vcs
FROM HistoFactTiers
UNION select TypeTiers,TiersId, Ref, Nom, Journal, Piece,Date, Fact,paiem,payé,annee,rem,vcs
FROM HistoPaiemTiers;

