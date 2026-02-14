/* Requête : GroupeCompteQryResultat */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT 0 AS id, "RESULT" AS ref, "RESULTAT" AS Description, Sum(IIf([RD]="D",[Lignes]![Total]*-1,[lignes]![Total]))*-1 AS Total, Ca.Ca, [Total]/[Ca] AS Prc, Date.Debut, Date.Fin
FROM [Date], Ca, Pieds INNER JOIN (GroupeCompte INNER JOIN (Cat INNER JOIN Lignes ON Cat.Id = Lignes.Cat) ON GroupeCompte.Id = Cat.Groupe) ON Pieds.id = Lignes.IdPieds
WHERE (((Pieds.Date)>=[debut] And (Pieds.Date)<=[fin]) AND ((Cat.Cpte) Like "6*" Or (Cat.Cpte) Like "7*"))
GROUP BY 0, "RESULT", "RESULTAT", Ca.Ca, Date.Debut, Date.Fin;

