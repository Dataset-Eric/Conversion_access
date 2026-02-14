/* Requête : BalAgee_7_groupe */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT BalAgee_6_zero.TypeTiers, BalAgee_6_zero.LibTypeTiers, BalAgee_6_zero.TiersId, BalAgee_6_zero.Ref, BalAgee_6_zero.Nom, Sum(Round([T0],2)) AS TT0, Sum(Round([T1],2)) AS TT1, Sum(Round([T2],2)) AS TT2, Sum(Round([T3],2)) AS TT3, Sum(Round([T4],2)) AS TT4, Sum(Round([T5],2)) AS TT5, Sum(Round([T6],2)) AS TT6, Sum(Round([T7],2)) AS TT7, Sum(Round([T8],2)) AS TT8, Sum(Round([Total],2)) AS TTotal
FROM BalAgee_6_zero
GROUP BY BalAgee_6_zero.TypeTiers, BalAgee_6_zero.LibTypeTiers, BalAgee_6_zero.TiersId, BalAgee_6_zero.Ref, BalAgee_6_zero.Nom
ORDER BY BalAgee_6_zero.Ref;

