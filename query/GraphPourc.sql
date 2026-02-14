/* Requête : GraphPourc */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeCat.num, TypeCat.idType, TypeCat.LibType, Sum(Lignes.Total) AS Total, GraphPourcVentes.SommeDeTotal AS Ventes, [Total]/[Ventes] AS Pourc
FROM Param, GraphPourcVentes, TypeCat INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON Pieds.id = Lignes.IdPieds) ON TypeCat.idType = Cat.TypeCat
WHERE (((Cat.Cpte) Like "6*") And ((Pieds.Date)>=[datede] And (Pieds.Date)<=[datea]) And ((Pieds.Annee)=param!Annee))
GROUP BY TypeCat.num, TypeCat.idType, TypeCat.LibType, GraphPourcVentes.SommeDeTotal
ORDER BY TypeCat.num;

