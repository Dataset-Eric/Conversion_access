/* Requête : Total_ca_date */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum([Lignes].[Total]) AS CA
FROM [Date], Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[debut] And ([Pieds].[Date])<=[fin]) And (([Cat].[TypeCat])="v"));

