/* Requête : RappGroupeTiersCaAnFusion */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT RappGroupeTiersCaAn.Groupe, RappGroupeTiersCaAn.TypeTiers, RappGroupeTiersCaAn.LibTypeTiers, RappGroupeTiersCaAn.RefGroupeTiers, RappGroupeTiersCaAn.GroupeTiers, RappGroupeTiersCaAn.Ref, RappGroupeTiersCaAn.Nom, Sum(RappGroupeTiersCaAn.Total1) AS Total1, Total_ca_Param.ca AS CA1, Sum(RappGroupeTiersCaAn.p1) AS P1, Sum(RappGroupeTiersCaAn.Total2) AS Total2, Total_ca_Param_an2.ca AS CA2, Sum(RappGroupeTiersCaAn.p2) AS P2, IIf([total2]<>0,[Total1]/[Total2],0) AS Ecart, Param.Annee, Param.Annee2, Param.DateDe AS debut, Param.DateA AS fin
FROM RappGroupeTiersCaAn, Param, Total_ca_Param, Total_ca_Param_an2
GROUP BY RappGroupeTiersCaAn.Groupe, RappGroupeTiersCaAn.TypeTiers, RappGroupeTiersCaAn.LibTypeTiers, RappGroupeTiersCaAn.RefGroupeTiers, RappGroupeTiersCaAn.GroupeTiers, RappGroupeTiersCaAn.Ref, RappGroupeTiersCaAn.Nom, Total_ca_Param.ca, Total_ca_Param_an2.ca, Param.Annee, Param.Annee2, Param.DateDe, Param.DateA;

