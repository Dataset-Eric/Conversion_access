/* Requête : GraphPourcResultat */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT "0" AS num, 99 AS idType, "Resultat" AS LibType, Sum(IIf([cat]![rd]="D",[Lignes]![Total]*-1,[lignes]![Total])) AS Total, GraphPourcVentes.SommeDeTotal AS Ventes, [Total]/[Ventes] AS Pourc
FROM Param, GraphPourcVentes, TypeCat INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON Pieds.id = Lignes.IdPieds) ON TypeCat.idType = Cat.TypeCat
WHERE (((Pieds.Date)>=[datede] And (Pieds.Date)<=[datea]) AND ((Cat.Cpte) Like "6*" Or (Cat.Cpte) Like "7*"))
GROUP BY "0", 99, "Resultat", GraphPourcVentes.SommeDeTotal
ORDER BY "0";

