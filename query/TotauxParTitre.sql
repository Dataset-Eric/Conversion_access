/* Requête : TotauxParTitre */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Cat.Titre, Cat.Cpte, Cat.NomCat, Cat.RD, 0/100 AS Total
FROM Cat
WHERE (((Cat.Titre)=Yes));

