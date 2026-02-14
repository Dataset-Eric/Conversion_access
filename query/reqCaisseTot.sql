/* Requête : reqCaisseTot */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [reqCaisseDet].[annee], [reqCaisseDet].[JOURNAL], [reqCaisseDet].[LibTypeTiers], [reqCaisseDet].[TypePaiement], [reqCaisseDet].[Nom], [SI].[SI], Sum([reqCaisseDet].[Montant]) AS Montant
FROM reqCaisseDet INNER JOIN SI ON [reqCaisseDet].[JOURNAL]=[SI].[JOURNAL]
GROUP BY [reqCaisseDet].[annee], [reqCaisseDet].[JOURNAL], [reqCaisseDet].[LibTypeTiers], [reqCaisseDet].[TypePaiement], [reqCaisseDet].[Nom], [SI].[SI]
ORDER BY [reqCaisseDet].[JOURNAL];

