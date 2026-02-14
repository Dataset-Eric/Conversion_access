/* Requête : GraphGroupeTiers4 */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT Groupe,RefGroupeTiers,GroupeTiers, Total, Rec, P, Debut, Fin
FROM GraphGroupeTiers2
UNION SELECT Groupe,RefGroupeTiers,GroupeTiers, Total, Rec, P, Debut, Fin
FROM GraphGroupeTiers3_Resultat;

