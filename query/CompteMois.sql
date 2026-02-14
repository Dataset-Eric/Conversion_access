/* Requête : CompteMois */
/* Type    : CROSSTAB */
/* ---------------------------------------- */

TRANSFORM Sum([Lignes].[Total]) AS Total
SELECT [TypeCat].[idType], [TypeCat].[num], [TypeCat].[LibType], [Cat].[Cpte], [Cat].[NomCat], [Param].[DateDe], [Param].[DateA], [Param].[Annee], [CompteMoisTot].[Total] AS Tot
FROM Param, TypeCat INNER JOIN (Pieds INNER JOIN ((Cat INNER JOIN CompteMoisTot ON [Cat].[Cpte]=[CompteMoisTot].[Cpte]) INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [TypeCat].[idType]=[Cat].[TypeCat]
WHERE ((([Pieds].[Date])>=[DateDe] And ([Pieds].[Date])<=[DateA]))
GROUP BY [TypeCat].[idType], [TypeCat].[num], [TypeCat].[LibType], [Cat].[Cpte], [Cat].[NomCat], [Param].[DateDe], [Param].[DateA], [Param].[Annee], [CompteMoisTot].[Total]
ORDER BY [TypeCat].[num]
PIVOT fctMois(Month([date])) In ("Janvier","Février","Mars","Avril","Mai","Juin","Juillet","Août","Septembre","Octobre","Novembre","Décembre");

