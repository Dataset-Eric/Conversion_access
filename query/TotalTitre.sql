/* Requête : TotalTitre */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Cat.Cpte, Cat.NomCat, Cat.Titre, totTitre([cpte]) AS Total
FROM Cat
WHERE (((Cat.Titre)=True))
ORDER BY Cat.Cpte;

