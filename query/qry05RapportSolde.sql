/* Requête : qry05RapportSolde */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Qry04Total.TypeTiers, Qry04Total.TiersId, Qry04Total.ref, Qry04Total.Nom, Qry04Total.FP, IIf([1] Is Null,0,[1]) AS 01, IIf([2] Is Null,0,[2]) AS 02, IIf([3] Is Null,0,[3]) AS 03, IIf([4] Is Null,0,[4]) AS 04, IIf([5] Is Null,0,[5]) AS 05, IIf([6] Is Null,0,[6]) AS 06, IIf([7] Is Null,0,[7]) AS 07, IIf([8] Is Null,0,[8]) AS 08, IIf([9] Is Null,0,[9]) AS 09, IIf([qry04Total]![10] Is Null,0,[qry04Total]![10]) AS 10, IIf([qry04Total]![11] Is Null,0,[qry04Total]![11]) AS 11, IIf([qry04Total]![12] Is Null,0,[qry04Total]![12]) AS 12, [01]+[02]+[03]+[04]+[05]+[06]+[07]+[08]+[09]+[10]+[11]+[12] AS 13
FROM Qry04Total
ORDER BY Qry04Total.TypeTiers, Qry04Total.TiersId, Qry04Total.ref, Qry04Total.Nom, Qry04Total.FP;

