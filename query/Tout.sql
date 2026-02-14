/* Requête : Tout */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Pieds].[Type], [Pieds].[Journal], [Pieds].[Date], [Pieds].[Piece], [Tiers].[Ref], [Tiers].[Nom], [Cat].[Cpte], [Cat].[NomCat], [Cat].[TypeCat], [Cat].[RD], [Lignes].[Htva], [Lignes].[Tva], [Lignes].[Total]
FROM [Date], Tiers INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [Tiers].[id]=[Pieds].[TiersId]
WHERE ((([Pieds].[Date])>=[date]![debut] And ([Pieds].[Date])<=[date]![fin]))
ORDER BY [Pieds].[Date], [Pieds].[Piece];

