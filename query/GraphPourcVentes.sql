/* Requête : GraphPourcVentes */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeCat.num, TypeCat.idType, TypeCat.LibType, Sum(Lignes.Total) AS SommeDeTotal
FROM Param, ((Pieds INNER JOIN Lignes ON Pieds.id=Lignes.IdPieds) INNER JOIN Cat ON Lignes.Cat=Cat.Id) INNER JOIN TypeCat ON Cat.TypeCat=TypeCat.idType
WHERE (((Pieds.Date)>=[datede] And (Pieds.Date)<=[datea]))
GROUP BY TypeCat.num, TypeCat.idType, TypeCat.LibType
HAVING (((TypeCat.idType)="v"))
ORDER BY TypeCat.num;

