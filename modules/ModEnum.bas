Attribute VB_Name = "ModEnum"
'=============================================================
' Module : ModEnum
' Description : Enumeration des etats de formulaire (ajout, consultation, edition)
' Utilisation : Variable globale Etat utilisee par les formulaires pour gerer le mode courant
'=============================================================
Option Compare Database
Option Explicit

Public Enum Etats
    AJOUTER
    CONSULTER
    EDITER
End Enum

Public Etat As Etats
