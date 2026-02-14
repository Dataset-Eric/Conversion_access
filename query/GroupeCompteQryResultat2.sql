/* Requête : GroupeCompteQryResultat2 */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT Id,Ref,Description, Total, Ca,Prc, Debut, Fin
FROM GroupeCompteQry
UNION select Id, Ref, Description,Total, Ca,Prc, Debut, Fin
FROM GroupeCompteQryResultat;

