# 📄 POC Apache POI — Mutuelle Brochure

> **Tech Lead Note :** Ce projet est un POC dédié à la démonstration des APIs Apache POI pour les développeurs. Il couvre PPTX, XLSX (standard + avancé + streaming) et DOCX, dans un contexte métier mutuelle. Chaque endpoint est documenté et annoté pour guider l'apprentissage.

---

## 🛠️ Stack Technique

| Couche             | Technologie                        | Version                                       |
|--------------------|------------------------------------|-----------------------------------------------|
| Langage            | Java                               | **21 LTS** (cible : 25 dès disponibilité JDK) |
| Framework          | Spring Boot                        | **4.0.0**                                     |
| Spring Framework   | Spring Framework                   | **7.x**                                       |
| Génération fichiers| **Apache POI**                     | **5.5.1**                                     |
| Null Safety        | JSpecify                           | 1.0.0                                         |
| ORM                | Spring Data JPA + Hibernate 7      | (géré Boot)                                   |
| Base de données    | H2 (en mémoire)                    | (géré Boot)                                   |
| Templates          | Thymeleaf + Bootstrap 5.3          |                                               |
| CSV                | OpenCSV                            | 5.9                                           |
| Build              | Maven                              | 3.9+                                          |

---

## 🏗️ Architecture

```
┌─────────────────────────────────────────────────────────┐
│                  Navigateur / curl                       │
└──────────────────────────┬──────────────────────────────┘
                           │ HTTP
┌──────────────────────────▼──────────────────────────────┐
│              BrochureController                          │
│  (injection constructeur, @NullMarked, SLF4J)           │
└──┬──────────┬──────────┬──────────┬────────────────┬────┘
   │          │          │          │                │
   ▼          ▼          ▼          ▼                ▼
BrochureService  WordExport  ExcelAdvanced  ExcelStreaming  CsvImport/XlsxImport
(PPTX + XLSX)   (DOCX)      Showcase       Service         Service
                │
    Apache POI 5.4.0
    ┌──────────┬────────────┬──────────┐
    │  XSLF    │   XSSF     │  XWPF   │
    │ (PPTX)   │  (XLSX)    │ (DOCX)  │
    └──────────┴────────────┴──────────┘
              │
    Spring Data JPA → H2 (mem)
```

---

## 🚀 Démarrage rapide

### Prérequis

- **Java 21 LTS** minimum (JDK 25 dès sa disponibilité — changez `java.version` dans `pom.xml`)
- **Maven 3.9+**

### Lancer l'application

```bash
git clone <repo-url>
cd POC-Apache-POI
mvn spring-boot:run
```

Application disponible sur **http://localhost:8080**

### H2 Console

- URL : http://localhost:8080/h2-console
- JDBC URL : `jdbc:h2:mem:testdb`  |  User : `sa`  |  Password : `password`

---

## 📡 Référence des Endpoints

### Pages Web (Thymeleaf)

| Méthode | URL           | Description                              |
|---------|---------------|------------------------------------------|
| GET     | `/`           | Page d'accueil — liste des adhérents     |
| GET     | `/historique` | Historique des modifications (diff XLSX) |

### APIs d'export Apache POI

| Méthode | URL                                    | Format | API POI principale               | Description |
|---------|----------------------------------------|--------|----------------------------------|-------------|
| GET     | `/api/brochure/generate/{id}`          | PPTX   | `XMLSlideShow` + XDDF            | Brochure PPTX avec graphiques natifs BAR + RADAR |
| GET     | `/api/brochure/generate-xlsx/{id}`     | XLSX   | `XSSFWorkbook`                   | Fiche XLSX mono-client stylisée |
| GET     | `/api/brochure/export-xlsx`            | XLSX   | `XSSFWorkbook`                   | Export XLSX tous clients |
| GET     | `/api/export/docx`                     | DOCX   | `XWPFDocument`                   | Rapport Word page de garde + tableau |
| GET     | `/api/export/xlsx-advanced`            | XLSX   | `XSSFWorkbook` (formules + CF)   | Formules + Conditional Formatting + DataValidation |
| GET     | `/api/export/xlsx-streaming?rows=5000` | XLSX   | `SXSSFWorkbook`                  | Export grandes volumétries (streaming) |

### APIs d'import

| Méthode | URL             | Description |
|---------|-----------------|-------------|
| POST    | `/import/csv`   | Import CSV (séparateur `;`) — upsert par nom+prénom |
| POST    | `/import/xlsx`  | Import XLSX modifié — détection diffs + historique |

### Exemples curl

```bash
# Brochure PPTX client ID 1
curl -OJ http://localhost:8080/api/brochure/generate/1

# Rapport Word tous clients
curl -OJ http://localhost:8080/api/export/docx

# XLSX avancé (formules + conditional formatting)
curl -OJ http://localhost:8080/api/export/xlsx-advanced

# XLSX streaming 50 000 lignes
curl -OJ "http://localhost:8080/api/export/xlsx-streaming?rows=50000"

# Import CSV
curl -F "file=@adherents.csv" http://localhost:8080/import/csv
```

---

## 🗂️ Matrice des APIs Apache POI démontrées

| Service                        | API POI                                   | Fonctionnalité |
|--------------------------------|-------------------------------------------|----------------|
| `BrochureService`              | `XMLSlideShow` / XSLF                     | Template PPTX, remplacement placeholders |
| `BrochureService`              | `XDDFBarChartData`                        | Graphique en barres natif (éditable PowerPoint) |
| `BrochureService`              | `XDDFRadarChartData` + `RadarStyle.FILLED`| Graphique radar natif |
| `BrochureService`              | `XSSFWorkbook` + `CellStyle`             | Styles, couleurs, bordures, formats numériques |
| `BrochureService`              | `CellRangeAddress`                        | Fusion de cellules (merge) |
| `WordExportService`            | `XWPFDocument`                            | Création document Word from scratch |
| `WordExportService`            | `XWPFTable` / `XWPFTableCell`            | Tableau Word avec couleurs de fond cellule |
| `WordExportService`            | `XWPFParagraph` / `XWPFRun`             | Gras, couleur police, taille, alignement |
| `ExcelAdvancedShowcaseService` | `Cell.setCellFormula()`                   | Formules SUM, AVERAGE, IF imbriquées |
| `ExcelAdvancedShowcaseService` | `SheetConditionalFormatting`             | Coloration auto selon seuils |
| `ExcelAdvancedShowcaseService` | `DataValidation` / `DataValidationHelper` | Liste déroulante de validation |
| `ExcelAdvancedShowcaseService` | `Sheet.createFreezePane()`                | Gel ligne d'en-tête |
| `ExcelAdvancedShowcaseService` | `Sheet.setAutoFilter()`                   | Filtres automatiques |
| `ExcelAdvancedShowcaseService` | Multi-feuilles `XSSFWorkbook`             | 3 onglets : données + synthèse + guide |
| `ExcelStreamingService`        | `SXSSFWorkbook`                           | Streaming, fenêtre mémoire configurable |
| `ExcelStreamingService`        | `SXSSFWorkbook.setCompressTempFiles()`    | Compression fichiers temp |
| `ExcelStreamingService`        | `SXSSFWorkbook.dispose()`                 | Libération obligatoire ressources temp |
| `CsvImportService`             | OpenCSV `CSVReader`                       | Lecture CSV séparateur configurable, upsert |
| `XlsxImportService`            | `Workbook` / `Sheet` / `DataFormatter`    | Lecture XLSX, détection diffs, historique |

---

## 🛡️ Null Safety — Spring Boot 4 / JSpecify

### Stratégie `@NullMarked` au niveau du package

```java
// package-info.java — tous les types sont non-null par défaut
@NullMarked
package com.example.mutuelle_brochure;
import org.jspecify.annotations.NullMarked;
```

Les exceptions sont marquées explicitement avec `@Nullable` :

```java
// ID nullable avant persistance JPA
private @Nullable Long id;

// Ancienne valeur peut être null (premier enregistrement)
private @Nullable String ancienneValeur;
```

### Outil de vérification statique recommandé

IntelliJ IDEA détecte nativement JSpecify. Pour NullAway (compilation Maven) :

```xml
<dependency>
    <groupId>com.uber.nullaway</groupId>
    <artifactId>nullaway</artifactId>
    <version>0.10.x</version>
    <scope>provided</scope>
</dependency>
```

---

## 📁 Format CSV d'import

```
nom;prenom;cotisationAnnuelle;remboursementsSante;tauxUtilisation;garantiePrincipale
Dupont;Jean;1200.0;450.0;37.5;Sante Plus
Martin;Sophie;1500.0;1800.0;120.0;Premium Familiale
```

Valeurs garantie acceptées : `Essentielle`, `Sante Plus`, `Premium Familiale`

---

## ➕ Étendre le POC — Guide développeur

### Ajouter un nouveau format (ex: ODS LibreOffice)

1. Créer `OdsExportService.java` avec `@Service`
2. Implémenter `byte[] generer(List<StatistiquesClient> clients)`
3. Ajouter l'injection dans le constructeur de `BrochureController`
4. Ajouter un endpoint `GET /api/export/ods`
5. Ajouter un bouton dans `index.html`

### Ajouter une démo POI (ex: XSSFPivotTable)

```java
// Dans ExcelAdvancedShowcaseService.java
XSSFSheet pivotSheet = wb.createSheet("Pivot");
AreaReference sourceArea = new AreaReference(
    new CellReference(0, 0),
    new CellReference(clients.size(), 6),
    SpreadsheetVersion.EXCEL2007);
XSSFPivotTable pivot = pivotSheet.createPivotTable(
    sourceArea, new CellReference("A1"), dataSheet);
pivot.addRowLabel(1);           // Nom
pivot.addColLabel(3);           // Garantie
pivot.addColumnLabel(DataConsolidateFunction.SUM, 4, "Cotisation totale");
```

---

## ⚠️ Limitations connues

| Limitation | Description | Contournement |
|------------|-------------|---------------|
| `SXSSFWorkbook` | Pas de conditional formatting | `XSSFWorkbook` pour fichiers < 50K lignes |
| Charts XDDF | Non rendus dans LibreOffice | Comportement attendu (format MS Office) |
| H2 in-memory | Données réinitialisées au redémarrage | Passer à PostgreSQL en prod |
| `XSSFPivotTable` | Support limité dans POI (pas dans ce POC) | À ajouter selon besoin |

---

## 📚 Ressources

- [Apache POI Documentation](https://poi.apache.org/components/)
- [POI XSSF Quick Guide](https://poi.apache.org/components/spreadsheet/quick-guide.html)
- [JSpecify — Null Safety](https://jspecify.dev/)
- [Spring Framework 7 — Null Safety](https://docs.spring.io/spring-framework/reference/core/null-safety.html)
- [Spring Boot 4 Migration Guide](https://github.com/spring-projects/spring-boot/wiki/Spring-Boot-4.0-Migration-Guide)

---

## 🧑‍💻 Build & Run

```bash
mvn compile               # Compiler
mvn test                  # Lancer les tests
mvn package -DskipTests   # Packager
java -jar target/mutuelle-brochure-0.0.1-SNAPSHOT.jar  # Exécuter
```

---

*Tech Lead : ce POC est conçu pour évoluer. Chaque service est indépendant, documenté et injectable. Suivez le pattern existant pour ajouter vos propres démonstrations.*
