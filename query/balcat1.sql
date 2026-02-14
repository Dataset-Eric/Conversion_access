/* Requête : balcat1 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT BalCat.num, BalCat.type, BalCat.TypeCat1, BalCat.LibType, BalCat.Cpte, BalCat.NomCat, BalCat.Htva, BalCat.tva, BalCat.total, BalCat.RD, TotalVentes.Vtotal
FROM BalCat, TotalVentes
GROUP BY BalCat.num, BalCat.type, BalCat.TypeCat1, BalCat.LibType, BalCat.Cpte, BalCat.NomCat, BalCat.Htva, BalCat.tva, BalCat.total, BalCat.RD, TotalVentes.Vtotal
HAVING (((BalCat.Cpte)<>"999999"));

