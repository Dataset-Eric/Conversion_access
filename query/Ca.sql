/* Requête : Ca */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(Lignes.Total) AS Ca
FROM [Date], Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds
WHERE (((Cat.Cpte) Like "70*") And ((Pieds.Date)>=[debut] And (Pieds.Date)<=[fin]));

