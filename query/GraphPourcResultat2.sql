/* Requête : GraphPourcResultat2 */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT GraphPourc.num, GraphPourc.idType, GraphPourc.LibType, GraphPourc.Total, GraphPourc.Ventes, GraphPourc.Pourc
FROM GraphPourc
UNION select num, idtype, libtype, total, ventes,pourc 
from graphpourcresultat;

