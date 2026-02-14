/* Requête : RappTitre2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Cat].[Id], [Cat].[Cpte], [Cat].[NomCat], [Cat].[TypeCat], [Cat].[RD], [Cat].[Taux], [Cat].[Titre], [RappTitre].[Ref], [RappTitre].[Nom], [RappTitre].[SommeDeTotal]
FROM Cat LEFT JOIN RappTitre ON [Cat].[Id]=[RappTitre].[Cat]
ORDER BY [Cat].[Cpte];

