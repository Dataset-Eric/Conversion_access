/* Requête : MajDateEcheanceFact */
/* Type    : UPDATE */
/* ---------------------------------------- */

UPDATE Pieds SET Pieds.Echeance = [date]
WHERE (((Pieds.Echeance) Is Null));

