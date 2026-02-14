/* Requête : HistoArt2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT HistoArt.Id, HistoArt.Doc, HistoArt.Jou, HistoArt.Date, HistoArt.DateEch, HistoArt.cle1, Sum(HistoArt.Total) AS TVAC
FROM HistoArt
GROUP BY HistoArt.Id, HistoArt.Doc, HistoArt.Jou, HistoArt.Date, HistoArt.DateEch, HistoArt.cle1;

