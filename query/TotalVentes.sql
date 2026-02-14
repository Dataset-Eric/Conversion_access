/* Requête : TotalVentes */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Sum(IIf(cat![RD]="D",[lignes]![htva]*(-1),[lignes]![htva])) AS VHtva, Sum(IIf(cat![RD]="D",[lignes]![Tva]*(-1),[lignes]![tva])) AS Vtva, Sum(IIf(cat![RD]="D",[lignes]![total]*(-1),[lignes]![total])) AS Vtotal
FROM TypeCat INNER JOIN (Pieds INNER JOIN (Cat INNER JOIN Lignes ON [Cat].[Id]=[Lignes].[Cat]) ON [Pieds].[id]=[Lignes].[IdPieds]) ON [TypeCat].[idType]=[Cat].[TypeCat]
WHERE ((([Pieds].[Date])>=[forms]![filtrerapp03]![txtdate1] And ([Pieds].[Date])<=[forms]![filtrerapp03]![txtdate2]))
GROUP BY [Cat].[TypeCat]
HAVING (((Cat.TypeCat)="v"));

