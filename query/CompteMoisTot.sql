/* Requête : CompteMoisTot */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Cat].[Cpte], Sum([Lignes].[Total]) AS Total
FROM Param, Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[DateDe] And ([Pieds].[Date])<=[DateA]))
GROUP BY [Cat].[Cpte];

