/* Requête : ConsCategorie */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Lignes].[Cat], [Cat].[Cpte], [Cat].[NomCat], [Pieds].[Date], [Pieds].[Journal], [Pieds].[Piece], [Pieds].[TiersId], [Tiers].[Ref], [Pieds].[Type], [Tiers].[Nom], [Pieds].[Echeance], [Pieds].[RefDoc], [Pieds].[Rem], [Lignes].[Total], [Lignes].[flag], [Lignes].[Rem] AS RemL
FROM [Date], (Tiers INNER JOIN Pieds ON [Tiers].[id]=[Pieds].[TiersId]) INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[debut] And ([Pieds].[Date])<=[fin]))
ORDER BY [Cat].[Cpte], [Pieds].[Date], [Pieds].[Journal], [Pieds].[Piece];

