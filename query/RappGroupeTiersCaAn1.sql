/* Requête : RappGroupeTiersCaAn1 */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO RappGroupeTiersCaAn ( Groupe, TypeTiers, LibTypeTiers, RefGroupeTiers, GroupeTiers, Ref, Nom, Annee, debut, fin, Total1, CA1, p1, Total2, CA2, P2 )
SELECT TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Pieds.Annee, Param.datede AS debut, Param.datea AS fin, Sum(IIf([cat]![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Total1, Total_ca_Param.ca AS CA1, Sum([lignes]![total])/[ca] AS p1, 0 AS Total2, 0 AS CA2, 0 AS p2
FROM Param, Total_ca_Param, TypeTiers INNER JOIN ((GroupeTiers INNER JOIN Tiers ON GroupeTiers.ID = Tiers.GroupeTiers) INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON Pieds.id = Lignes.IdPieds) ON Tiers.id = Pieds.TiersId) ON TypeTiers.TypeTiers = Tiers.TypeTiers
WHERE (((Pieds.Date)>=[DateDe] And (Pieds.Date)<=[dateA]) AND ((Cat.Cpte) Like "6*" Or (Cat.Cpte) Like "7*"))
GROUP BY TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Pieds.Annee, Param.datede, Param.datea, Total_ca_Param.ca, 0, 0, 0;

