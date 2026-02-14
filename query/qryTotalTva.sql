/* Requête : qryTotalTva */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [PiedsV].[Id], Sum([PiedsV].[TotHtva]) AS TotHtva, Sum([PiedsV].[TotTva]) AS TotTva, Sum([PiedsV].[TotTvac]) AS TotTvac
FROM PiedsV INNER JOIN LignesV ON [PiedsV].[Id] = [LignesV].[IdVente]
GROUP BY [PiedsV].[Id];

