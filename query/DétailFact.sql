/* Requête : DétailFact */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Jou].[TYPEJ], [Pieds].[Journal] AS codeJou, [Jou].[JOURNAL] AS Nomjou, [Pieds].[Piece], [Pieds].[Date], [Tiers].[Nom], [Pieds].[Type], [Pieds].[Echeance], [Pieds].[RefDoc], [Cat].[Cpte], [Cat].[NomCat], [Cat].[TypeCat], [Cat].[RD], [Lignes].[Taux], [Lignes].[Htva], [Lignes].[Tva], [Lignes].[Total], [Pieds].[Annee], [Pieds].[payé]
FROM Param, (Jou INNER JOIN (Tiers INNER JOIN Pieds ON [Tiers].[id]=[Pieds].[TiersId]) ON [Jou].[CODEJ]=[Pieds].[Journal]) INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[DateDe] And ([Pieds].[Date])<=[DateA]))
ORDER BY [Jou].[TYPEJ], [Pieds].[Journal], [Pieds].[Piece], [Pieds].[Date], [Cat].[Cpte];

