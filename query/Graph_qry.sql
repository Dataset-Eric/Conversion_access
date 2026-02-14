/* Requête : Graph_qry */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Format(Month([Date]),"00") AS Mois, [Cat].[Id], [Cat].[Cpte], [Cat].[NomCat], Sum([Lignes].[Total]) AS SommeDeTotal
FROM (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) INNER JOIN Pieds ON [Lignes].[IdPieds]=[Pieds].[id]
GROUP BY Format(Month([Date]),"00"), [Cat].[Id], [Cat].[Cpte], [Cat].[NomCat];

