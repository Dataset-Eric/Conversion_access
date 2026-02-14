/* Requête : RappGroupeTiersCa */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Sum(IIf([cat]![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Total, Total_ca_Param.CA AS ca, Sum([lignes]![total])/[ca] AS p, Param.DateDe AS debut, Param.DateA AS fin
FROM Param, Total_ca_Param, TypeTiers INNER JOIN ((GroupeTiers INNER JOIN Tiers ON GroupeTiers.ID=Tiers.GroupeTiers) INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds) ON Tiers.id=Pieds.TiersId) ON TypeTiers.TypeTiers=Tiers.TypeTiers
WHERE (((Pieds.Date)>=[datede] And (Pieds.Date)<=[dateA]) AND ((Cat.Cpte) Like "6*" Or (Cat.Cpte) Like "7*"))
GROUP BY TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Total_ca_Param.CA, Param.DateDe, Param.DateA;

