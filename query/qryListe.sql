/* Requête : qryListe */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Pieds].[TiersId], [Tiers].[Nom], [Pieds].[Type], [Pieds].[Date], [Pieds].[RefDoc]
FROM Tiers INNER JOIN Pieds ON [Tiers].[id]=[Pieds].[TiersId];

