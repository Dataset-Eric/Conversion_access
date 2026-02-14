/* Requête : BalAgee_4_filtre */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Tiers].[TypeTiers], [TypeTiers].[LibTypeTiers], [BalAgee_3_fusion].[TiersId], [Tiers].[Ref], [Tiers].[Nom], [BalAgee_3_fusion].[Echeance], [BalAgee_3_fusion].[Journal], [BalAgee_3_fusion].[numDoc], [BalAgee_3_fusion].[Date], [BalAgee_3_fusion].[Annee], [BalAgee_3_fusion].[payé], [BalAgee_3_fusion].[montant], [BalAgee_3_fusion].[Rem], [ParamAgee].[DateRef], Tranche([DateRef],[echeance]) AS Tr, IIf([Lettrage]=True,False,[payé]) AS filtrePayé
FROM ParamAgee, TypeTiers INNER JOIN (BalAgee_3_fusion INNER JOIN Tiers ON [BalAgee_3_fusion].[TiersId]=[Tiers].[id]) ON [TypeTiers].[TypeTiers]=[Tiers].[TypeTiers]
WHERE ((([Tiers].[TypeTiers])=[paramAgee]![TypeTiers]) And (([Tiers].[Ref])>=[ParamAgee]![TiersDe] And ([Tiers].[Ref])<=[ParamAgee]![TiersA]) And (([BalAgee_3_fusion].[Journal]) Not Like "OUV*") And (([BalAgee_3_fusion].[Annee])=[paramagee]![annee]) And ((IIf([Lettrage]=True,False,[payé]))=0))
ORDER BY [BalAgee_3_fusion].[TiersId], [BalAgee_3_fusion].[Echeance], [BalAgee_3_fusion].[Journal], [BalAgee_3_fusion].[Date];

