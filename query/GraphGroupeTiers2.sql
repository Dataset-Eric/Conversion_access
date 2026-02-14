/* Requête : GraphGroupeTiers2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT GraphGroupeTiers.Groupe, GraphGroupeTiers.RefGroupeTiers, GraphGroupeTiers.GroupeTiers, Abs(Sum(GraphGroupeTiers!Total)) AS Total, Total_Recettes.Rec, [Total]/[rec] AS P, Date.Debut, Date.Fin
FROM GraphGroupeTiers, [Date], Total_Recettes
WHERE (((GraphGroupeTiers.Date)>=[debut] And (GraphGroupeTiers.Date)<=[fin]))
GROUP BY GraphGroupeTiers.Groupe, GraphGroupeTiers.RefGroupeTiers, GraphGroupeTiers.GroupeTiers, Total_Recettes.Rec, Date.Debut, Date.Fin;

