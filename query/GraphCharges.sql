/* Requête : GraphCharges */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [TypeCat].[num], [TypeCat].[LibType], Sum([Lignes].[Total]) AS Total
FROM (Cat INNER JOIN TypeCat ON [Cat].[TypeCat]=[TypeCat].[idType]) INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]
WHERE ((([Cat].[Cpte]) Like "6*" Or ([Cat].[Cpte]) Like "7*"))
GROUP BY [TypeCat].[num], [TypeCat].[LibType]
ORDER BY [TypeCat].[num];

