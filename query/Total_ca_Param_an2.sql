/* Requête : Total_ca_Param_an2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(Lignes.Total) AS CA
FROM Param, Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds
WHERE (((Pieds.Date)>=CDate(Day([DateDe]) & "-" & Month([datede]) & "-" & [Annee2]) And (Pieds.Date)<=CDate(Day([Datea]) & "-" & Month([datea]) & "-" & [Annee2])) AND ((Cat.Cpte) Like "70*"));

