/* Requête : GroupeCompteQry */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [GroupeCompte].[Id], [GroupeCompte].[Ref], [GroupeCompte].[Description], [Cat].[RD], Sum(IIf([RD]="D",[Lignes]![Total]*-1,[lignes]![Total])) AS Total, [Ca].[Ca], [Total]/[Ca] AS Prc, [Date].[Debut], [Date].[Fin]
FROM [Date], Ca, Pieds INNER JOIN (GroupeCompte INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [GroupeCompte].[Id]=[Cat].[Groupe]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[debut] And ([Pieds].[Date])<=[fin]) And (([Cat].[Cpte]) Like "6*" Or ([Cat].[Cpte]) Like "7*"))
GROUP BY [GroupeCompte].[Id], [GroupeCompte].[Ref], [GroupeCompte].[Description], [Cat].[RD], [Ca].[Ca], [Date].[Debut], [Date].[Fin]
ORDER BY [GroupeCompte].[Ref];

