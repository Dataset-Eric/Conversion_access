/* Requête : GrpCptRapp */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Left([Cpte],3) AS titre, [GroupeCompte].[Ref], [GroupeCompte].[Description], [Cat].[Cpte], [Cat].[NomCat], [Cat].[RD], Sum(IIf([RD]="D",[Lignes]![Total]*-1,[lignes]![Total])) AS Total, [Ca].[Ca], [Date].[Debut], [Date].[Fin]
FROM [Date], Ca, Pieds INNER JOIN (GroupeCompte INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [GroupeCompte].[Id]=[Cat].[Groupe]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[debut] And ([Pieds].[Date])<=[fin]) And (([Cat].[Cpte]) Like "6*" Or ([Cat].[Cpte]) Like "7*"))
GROUP BY Left([Cpte],3), [GroupeCompte].[Ref], [GroupeCompte].[Description], [Cat].[Cpte], [Cat].[NomCat], [Cat].[RD], [Ca].[Ca], [Date].[Debut], [Date].[Fin]
ORDER BY Left([Cpte],3), [Cat].[Cpte];

