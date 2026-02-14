/* Requête : Requête3 */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO piedsv ( Doc, Jou, [Date], DateEch, IdCli, Ref, rem, TotHtva, TotTva, TotTvac, Tva1, Tva2, Tva3, Tva4, Tva5, Htva1, Htva2, Htva3, Htva4, Htva5, TvaC1, TvaC2, TvaC3, TvaC4, TvaC5, Imprimé, Acpt )
SELECT [PiedsV].[Doc], [joudestination] AS Jou, Now() AS [Date], [PiedsV].[DateEch], [PiedsV].[IdCli], [PiedsV].[Ref], [PiedsV].[rem], [PiedsV].[TotHtva], [PiedsV].[TotTva], [PiedsV].[TotTvac], [PiedsV].[Tva1], [PiedsV].[Tva2], [PiedsV].[Tva3], [PiedsV].[Tva4], [PiedsV].[Tva5], [PiedsV].[Htva1], [PiedsV].[Htva2], [PiedsV].[Htva3], [PiedsV].[Htva4], [PiedsV].[Htva5], [PiedsV].[TvaC1], [PiedsV].[TvaC2], [PiedsV].[TvaC3], [PiedsV].[TvaC4], [PiedsV].[TvaC5], [PiedsV].[Imprimé], [PiedsV].[Acpt]
FROM PiedsV;

