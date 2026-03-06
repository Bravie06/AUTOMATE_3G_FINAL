# Automate de Reporting 3G NOKIA

Bienvenue dans l'Automate de Reporting 3G NOKIA ! Ce programme a été spécialement conçu pour analyser vos données brutes de télécommunications réseau 3G (fichiers Excel) et générer automatiquement un rapport final (KPIs formatés), tout en respectant scrupuleusement le code couleur et les exigences de l'entreprise.

*Points forts de cette solution :*
1. *Zéro configuration complexe :* Une interface graphique intuitive a été créée. Nul besoin de taper la moindre ligne de code.
2. *Autonome et isolé :* Le script d'installation s'occupe de gérer tout seul ses dépendances dans son propre dossier. Il ne modifiera pas le reste de votre ordinateur.
3. *Confidentialité totale :* Absolument *aucune donnée* n'est envoyée sur internet. Aucune API tierce n'est utilisée. Tout le traitement est exécuté *localement sur votre machine*. Vos données restent sécurisées.

---

## 💻 Pré-requis

La seule chose dont vous avez besoin sur votre ordinateur est *Python* (version 3.8 ou supérieure).
Si vous ne l'avez pas, téléchargez-le gratuitement sur : [https://www.python.org/downloads/](https://www.python.org/downloads/) 
(Lors de l'installation de Python sous Windows, veillez à bien cocher la case "Add python.exe to PATH" en bas de la fenêtre d'installation).

---

## 🚀 Installation & Utilisation

C'est très simple, suivez ces 3 étapes :

### 1. Lancer l'application
Faites simplement un *double-clic sur le fichier run.bat*.
* Lors du tout *premier lancement*, une petite fenêtre noire apparaîtra. Laissez-la faire ! Le programme est en train de s'installer silencieusement et de télécharger ses dépendances locales (Pandas, OpenPyxl). Cela ne prendra qu'une minute et n'aura besoin d'internet que pour cette seule fois.
* Pour les lancements suivants, l'interface graphique s'ouvrira quasi-instantanément.

### 2. Sélectionner vos fichiers dans l'interface
L'interface graphique va s'afficher. Remplissez les 3 champs en cliquant sur le bouton *"Parcourir"* :
* *1. Données Brutes 3G :* Sélectionnez le fichier Excel contenant vos données brutes téléchargées du réseau.
* *2. Modèle (Template) :* Sélectionnez le fichier Excel vierge contenant la mise en forme attendue par la hiérarchie.
* *3. Sauvegarder sous :* Choisissez le dossier et donnez un nom pour votre futur rapport (ex: Rapport_Final_3G.xlsx).

### 3. Générer le rapport !
* Cliquez sur le gros bouton vert *"⚙️ GENERER LE RAPPORT"*.
* Regardez la console d'avancement en bas : le programme vous dira exactement ce qu'il est en train de faire (lecture des données, calculs, mise en forme...).
* Une fenêtre "Terminé" apparaîtra quand le rapport sera prêt et sauvegardé au chemin que vous avez spécifié !