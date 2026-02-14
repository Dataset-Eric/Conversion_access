/* Requête : TotalParCompte */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Cat].[Cpte], [Cat].[NomCat], [Cat].[Groupe], Sum([Lignes].[Total]) AS Tot, [Ca].[Ca], [tot]/[ca] AS prc, [TotalParCompte1].[Tot] AS TotGroupe, [tot]/[totGroupe] AS prc2
FROM [Date], Ca, (Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) INNER JOIN TotalParCompte1 ON [Cat].[Groupe]=[TotalParCompte1].[Groupe]
WHERE ((([Pieds].[Date])>=[Debut] And ([Pieds].[Date])<=[fin]))
GROUP BY [Cat].[Cpte], [Cat].[NomCat], [Cat].[Groupe], [Ca].[Ca], [TotalParCompte1].[Tot];

