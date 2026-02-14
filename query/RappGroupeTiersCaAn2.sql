/* Requête : RappGroupeTiersCaAn2 */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO RappGroupeTiersCaAn ( Groupe, TypeTiers, LibTypeTiers, RefGroupeTiers, GroupeTiers, Ref, Nom, Annee, debut, fin, Total1, CA1, P1, Total2, CA2, P2 )
SELECT TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Pieds.Annee, CDate(Day([datede]) & "-" & Month([datede]) & "-" & [annee2]) AS debut, CDate(Day([datea]) & "-" & Month([datea]) & "-" & [annee2]) AS fin, 0 AS Total1, 0 AS CA1, 0 AS p1, Sum(IIf([cat]![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Total2, Total_ca_Param_an2.ca AS CA2, Sum([lignes]![total])/[ca2] AS p2
FROM Param, Total_ca_Param_an2, TypeTiers INNER JOIN ((GroupeTiers INNER JOIN Tiers ON GroupeTiers.ID=Tiers.GroupeTiers) INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds) ON Tiers.id=Pieds.TiersId) ON TypeTiers.TypeTiers=Tiers.TypeTiers
WHERE (((Pieds.Date)>=CDate(Day([datede]) & "-" & Month([datede]) & "-" & [annee2]) And (Pieds.Date)<=CDate(Day([datea]) & "-" & Month([datea]) & "-" & [annee2])) AND ((Cat.Cpte) Like "6*" Or (Cat.Cpte) Like "7*"))
GROUP BY TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Tiers.Ref, Tiers.Nom, Pieds.Annee, CDate(Day([datede]) & "-" & Month([datede]) & "-" & [annee2]), CDate(Day([datea]) & "-" & Month([datea]) & "-" & [annee2]), 0, 0, 0, Total_ca_Param_an2.ca;

