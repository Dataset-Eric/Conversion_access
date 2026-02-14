/* Requête : GroupeTiersAn */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Year([Date]) AS Annee, TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers, Abs(Sum(IIf([typeTiers]![RD]="D",[lignes]![total]*(-1),[lignes]![total]))) AS Total
FROM TypeTiers INNER JOIN (TypeCat INNER JOIN ((GroupeTiers INNER JOIN Tiers ON GroupeTiers.ID = Tiers.GroupeTiers) INNER JOIN ((Jou INNER JOIN Pieds ON Jou.CODEJ = Pieds.Journal) INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON Pieds.id = Lignes.IdPieds) ON Tiers.id = Pieds.TiersId) ON TypeCat.idType = Cat.TypeCat) ON TypeTiers.TypeTiers = Tiers.TypeTiers
GROUP BY Year([Date]), TypeTiers.Groupe, TypeTiers.TypeTiers, TypeTiers.LibTypeTiers, GroupeTiers.RefGroupeTiers, GroupeTiers.GroupeTiers
HAVING (((Year([Date]))>=2011))
ORDER BY Year([Date]), TypeTiers.Groupe;

