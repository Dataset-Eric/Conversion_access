/* Requête : HistoCli */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PiedsV.IdCli, PiedsV.Ref AS Cle1, Tiers.Nom, PiedsV.Id, PiedsV.Doc, PiedsV.Jou, PiedsV.Date, PiedsV.DateEch, PiedsV.Ref, PiedsV.TotTvac, PiedsV.Imprimé
FROM Tiers INNER JOIN PiedsV ON Tiers.id=PiedsV.IdCli;

