/* Requête : Total_ca_Param */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(Lignes.Total) AS CA
FROM Param, Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds
WHERE (((Pieds.Date)>=[datede] And (Pieds.Date)<=[dateA]) AND ((Cat.Cpte) Like "70*"));

