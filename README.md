# Mutuelle Brochure POC

Ce projet est une Preuve de Concept (POC) développée en **Spring Boot** démontrant la génération à la volée de brochures personnalisées sous forme de présentation **PowerPoint (.pptx)** pour les adhérents d'une mutuelle, à l'aide de la librairie **Apache POI**.

## Stack Technique
- Java 17+
- Spring Boot 3.x (Web, Data JPA)
- Base de données **H2** (In-Memory) avec jeux de données de test intégrés
- **Apache POI** (`poi-ooxml`) pour la lecture et la génération de présentations dynamiques
- **JFreeChart** intégré pour tracer des diagrammes graphiques sous forme d'images et les insérer dans les Slides
- **Thymeleaf** + Bootstrap 5.x pour l'interface de test rapide

## Fonctionnement de l'application
1. Au lancement de l'application, un premier bean crée dynamiquement un fichier de modèle nommé `template.pptx` à la racine (s'il n'existe pas déjà).
2. La base de données est automatiquement alimentée via le fichier `data.sql` avec de faux profils d'adhérents (statistiques fonctionnelles : cotisations, taux d'utilisation, encours des remboursements).
3. Via l'interface accessible sur la page d'accueil de l'application, l'utilisateur a la visibilité sur la base et peut générer une brochure.
4. L'algorithme (`BrochureService.java`) charge le fichier template de base :
   - Parcours tous les composants texte pour formater et remplacer les variables (`[PRENOM]`, `[COTISATION]`, etc)
   - Accole à la volée, sur le second visuel (Slide 2), un graphe comparatif en barres fraîchement généré
   - Crée nativement un tableau natif et propre sur les Slides via l'API _XSLFTable_ pour exposer les détails chiffrés.
5. Le fichier PPTX est streamé via l'API REST de téléchargement.

## Installation et Test

Pour compiler et tester sur votre environnement local :

```bash
# S'assurer d'être à la racine du POC
cd /chemin/vers/mutuelle-brochure-poc

# Compiler et lancer l'application avec Maven
mvn spring-boot:run
```
Accédez ensuite à l'interface depuis un navigateur web :
👉 **http://localhost:8080/**
