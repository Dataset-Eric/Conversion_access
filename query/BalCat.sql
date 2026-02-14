/* Requête : BalCat */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT TypeCat.num, Jou.TYPEJ AS type, Cat.TypeCat AS TypeCat1, TypeCat.LibType, Cat.Cpte, Cat.NomCat, Sum(IIf(cat![RD]="D",[lignes]![htva]*(-1),[lignes]![htva])) AS Htva, Sum(IIf(cat![RD]="D",[lignes]![Tva]*(-1),[lignes]![tva])) AS tva, Sum(IIf(cat![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS total, Cat.RD
FROM Param, TypeCat INNER JOIN ((Jou INNER JOIN Pieds ON Jou.CODEJ=Pieds.Journal) INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id=Lignes.Cat) ON Pieds.id=Lignes.IdPieds) ON TypeCat.idType=Cat.TypeCat
WHERE (((Pieds.Annee)=Param!Annee) And ((Pieds.Date)>=param!DateDe And (Pieds.Date)<=param!DateA))
GROUP BY TypeCat.num, Jou.TYPEJ, Cat.TypeCat, TypeCat.LibType, Cat.Cpte, Cat.NomCat, Cat.RD
ORDER BY TypeCat.num;

