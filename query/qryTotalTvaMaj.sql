/* Requête : qryTotalTvaMaj */
/* Type    : UPDATE */
/* ---------------------------------------- */

UPDATE qryTotalTva INNER JOIN PiedsV ON qryTotalTva.Id = PiedsV.Id SET PiedsV.TotHtva = [qryTotalTva]![tothtva], PiedsV.TotTva = [qrytotaltva]![tottva], PiedsV.TotTvac = [qryTotalTva]![TotTvac];

