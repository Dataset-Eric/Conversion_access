/* Requête : HistoArt */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [PiedsV].[Id], [PiedsV].[Doc], [PiedsV].[Jou], [PiedsV].[Date], [PiedsV].[DateEch], [PiedsV].[Ref] AS cle1, Sum([LignesV].[Total]) AS TVAC
FROM Tiers INNER JOIN (PiedsV INNER JOIN LignesV ON [PiedsV].[Id]=[LignesV].[IdVente]) ON [Tiers].[id]=[PiedsV].[IdCli]
WHERE ((([LignesV].[IdArt])=[forms]![frmart]![id]))
GROUP BY [PiedsV].[Id], [PiedsV].[Doc], [PiedsV].[Jou], [PiedsV].[Date], [PiedsV].[DateEch], [PiedsV].[Ref];

