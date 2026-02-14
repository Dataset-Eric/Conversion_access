/* Requête : TotalParCompte1 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Cat].[Groupe], Sum([Lignes].[Total]) AS Tot, [Ca].[Ca], [tot]/[ca] AS prc
FROM [Date], Ca, Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]
WHERE ((([Pieds].[Date])>=[Debut] And ([Pieds].[Date])<=[fin]))
GROUP BY [Cat].[Groupe], [Ca].[Ca];

