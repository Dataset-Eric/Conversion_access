/* Requête : GraphGroupeTiers3_Resultat */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT IIf(Sum([montant])<0,"REC","DEP") AS Groupe, "RES" AS RefGroupeTiers, Sum(PaiemDet.Montant) AS Total, "RESULTAT FINANCIER" AS GroupeTiers, Total_Recettes.Rec, [Total]/[Rec] AS P, Date.Debut, Date.Fin
FROM PaiemDet, [Date], Total_Recettes
WHERE (((PaiemDet.Date)>=[debut] And (PaiemDet.Date)<=[fin]))
GROUP BY "RES", "RESULTAT FINANCIER", Total_Recettes.Rec, Date.Debut, Date.Fin;

