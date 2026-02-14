/* Requête : FactAuto_01 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [PaiemExt].[annee], [Tiers].[TypeTiers], [PaiemDet].[Tiers], Sum([PaiemDet].[Montant]) AS TotPayé
FROM Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON [PaiemExt].[Id]=[PaiemDet].[IdExt]) ON [Tiers].[id]=[PaiemDet].[Tiers]
WHERE ((([PaiemDet].[Date])>=[forms]![frmParamFactAuto]![datedebut] And ([PaiemDet].[Date])<=[forms]![frmparamFactAuto]![DateFin]))
GROUP BY [PaiemExt].[annee], [Tiers].[TypeTiers], [PaiemDet].[Tiers], [PaiemDet].[Payé]
HAVING (((PaiemExt.annee)=forms!frmparamFactAuto!Annee) And ((Tiers.TypeTiers)=forms!frmparamFactAuto!TypeTiers) And ((PaiemDet.Payé)=False));

