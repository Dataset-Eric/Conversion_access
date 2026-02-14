/* Requête : CompteMoisGraph */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Cat].[Id] AS idCat, [TypeCat].[idType], [TypeCat].[num], [TypeCat].[LibType], [Cat].[Cpte], [Cat].[NomCat], Format(Month([date]),"00") AS NumMois, fctMois(Month([date])) AS M, Sum([Lignes].[Total]) AS Total, [Date].[Debut] AS DateDe, [Date].[Fin] AS DateA
FROM [Date], TypeCat INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [TypeCat].[idType]=[Cat].[TypeCat]
WHERE ((([Pieds].[Date])>=[Debut] And ([Pieds].[Date])<=[Fin]))
GROUP BY [Cat].[Id], [TypeCat].[idType], [TypeCat].[num], [TypeCat].[LibType], [Cat].[Cpte], [Cat].[NomCat], Format(Month([date]),"00"), fctMois(Month([date])), [Date].[Debut], [Date].[Fin]
ORDER BY [TypeCat].[num];

