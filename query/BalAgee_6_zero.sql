/* Requête : BalAgee_6_zero */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT BalAgee_5_Croisé.TypeTiers, BalAgee_5_Croisé.LibTypeTiers, BalAgee_5_Croisé.TiersId, BalAgee_5_Croisé.Ref, BalAgee_5_Croisé.Nom, BalAgee_5_Croisé.Echeance, BalAgee_5_Croisé.Date, BalAgee_5_Croisé.journal, BalAgee_5_Croisé.numDoc, BalAgee_5_Croisé.payé, BalAgee_5_Croisé.Rem, IIf(IsNull([balagee_5_croisé]![T0]),0,[balagee_5_croisé]![T0]) AS T0, IIf(IsNull([balagee_5_croisé]![T1]),0,[balagee_5_croisé]![T1]) AS T1, IIf(IsNull([balagee_5_croisé]![T2]),0,[balagee_5_croisé]![T2]) AS T2, IIf(IsNull([balagee_5_croisé]![T3]),0,[balagee_5_croisé]![T3]) AS T3, IIf(IsNull([balagee_5_croisé]![T4]),0,[balagee_5_croisé]![T4]) AS T4, IIf(IsNull([balagee_5_croisé]![T5]),0,[balagee_5_croisé]![T5]) AS T5, IIf(IsNull([balagee_5_croisé]![T6]),0,[balagee_5_croisé]![T6]) AS T6, IIf(IsNull([balagee_5_croisé]![T7]),0,[balagee_5_croisé]![T7]) AS T7, IIf(IsNull([balagee_5_croisé]![T8]),0,[balagee_5_croisé]![T8]) AS T8, [T0]+[T1]+[T2]+[T3]+[t4]+[t5]+[t6]+[t7]+[t8] AS Total
FROM BalAgee_5_Croisé;

