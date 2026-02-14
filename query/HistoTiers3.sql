/* Requête : HistoTiers3 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT HistoTiers2.TypeTiers, HistoTiers2.LibTypeTiers, HistoTiers2.Ref, HistoTiers2.Nom, Param.DateA, Param.DateDe, HistoTiers2.annee, HistoTiers2.Date, HistoTiers2.Journal, HistoTiers2.Piece, HistoTiers2.fact, HistoTiers2.paiem, HistoTiers2.payé, HistoTiers2.annee, HistoTiers2.rem, HistoTiers2.vcs
FROM HistoTiers2, Param
WHERE (((HistoTiers2.Date)>=[DATEDE] And (HistoTiers2.Date)<=[DATEA]) And ((HistoTiers2.annee)=param!annee))
ORDER BY HistoTiers2.Date;

