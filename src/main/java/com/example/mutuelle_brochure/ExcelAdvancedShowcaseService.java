package com.example.mutuelle_brochure;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.xssf.usermodel.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;

/**
 * Démontre les fonctionnalités avancées d'Apache POI pour les classeurs Excel.
 *
 * <h2>POI APIs démontrées</h2>
 * <ul>
 *   <li><strong>Formules Excel</strong> : SUM, AVERAGE, IF, COUNTIF via {@link Cell#setCellFormula}</li>
 *   <li><strong>Mise en forme conditionnelle</strong> : {@link SheetConditionalFormatting}
 *       — coloration automatique selon seuils</li>
 *   <li><strong>Validation de données</strong> : {@link DataValidation} — listes déroulantes</li>
 *   <li><strong>Plusieurs feuilles</strong> : onglet données + onglet synthèse</li>
 *   <li><strong>Freeze panes</strong> : {@link Sheet#createFreezePane} — lignes d'en-tête fixes</li>
 *   <li><strong>Filtres auto</strong> : {@link Sheet#setAutoFilter}</li>
 * </ul>
 *
 * <p>Endpoint : {@code GET /api/export/xlsx-advanced}
 */
@Service
public class ExcelAdvancedShowcaseService {

    private static final Logger log = LoggerFactory.getLogger(ExcelAdvancedShowcaseService.class);

    /**
     * Génère un classeur Excel avec formules, mise en forme conditionnelle
     * et validation de données.
     *
     * @param clients liste des adhérents (non-null)
     * @return contenu .xlsx en bytes
     */
    public byte[] genererClasseurAvance(List<StatistiquesClient> clients) throws IOException {
        log.info("Génération classeur Excel avancé pour {} clients", clients.size());

        try (XSSFWorkbook wb = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // ── Feuille 1 : données brutes avec formules ─────────────────────
            XSSFSheet dataSheet = wb.createSheet("Adhérents");
            creerFeuilleAdherents(wb, dataSheet, clients);

            // ── Feuille 2 : synthèse par garantie ────────────────────────────
            XSSFSheet synthSheet = wb.createSheet("Synthèse");
            creerFeuilleSynthese(wb, synthSheet, clients);

            // ── Feuille 3 : guide des APIs utilisées ─────────────────────────
            XSSFSheet guideSheet = wb.createSheet("Guide POI");
            creerFeuilleGuide(wb, guideSheet);

            // Activer la première feuille au démarrage
            wb.setActiveSheet(0);

            wb.write(out);
            return out.toByteArray();
        }
    }

    // ─── Feuille adhérents ────────────────────────────────────────────────────

    private void creerFeuilleAdherents(XSSFWorkbook wb, XSSFSheet sheet,
                                        List<StatistiquesClient> clients) {
        // Styles
        CellStyle headerStyle  = makeHeaderStyle(wb);
        CellStyle dataStyle    = makeDataStyle(wb);
        CellStyle numStyle     = makeNumStyle(wb);
        CellStyle pctStyle     = makePctStyle(wb);

        // ── En-tête ────────────────────────────────────────────────────────
        String[] headers = {
            "ID", "Nom", "Prénom", "Garantie",
            "Cotisation (€)", "Remboursement (€)", "Taux (%)",
            "Ratio R/C", "Statut"  // colonnes calculées par formule
        };
        Row headerRow = sheet.createRow(0);
        headerRow.setHeightInPoints(24);
        for (int c = 0; c < headers.length; c++) {
            Cell cell = headerRow.createCell(c);
            cell.setCellValue(headers[c]);
            cell.setCellStyle(headerStyle);
        }

        // Figer la ligne d'en-tête (freeze pane)
        sheet.createFreezePane(0, 1);

        // Filtres automatiques sur toute la plage de données
        sheet.setAutoFilter(new CellRangeAddress(0, 0, 0, headers.length - 1));

        // ── Données + formules ─────────────────────────────────────────────
        int startDataRow = 1;
        for (int i = 0; i < clients.size(); i++) {
            StatistiquesClient cl = clients.get(i);
            Row row = sheet.createRow(startDataRow + i);
            row.setHeightInPoints(20);
            int excelRow = startDataRow + i + 1; // index 1-based pour les formules Excel

            Long id = cl.getId();
            createCell(row, 0, id != null ? (double) id : 0,           numStyle);
            createCell(row, 1, cl.getNom(),                              dataStyle);
            createCell(row, 2, cl.getPrenom(),                           dataStyle);
            createCell(row, 3, cl.getGarantiePrincipale(),              dataStyle);
            createCell(row, 4, cl.getCotisationAnnuelle(),               numStyle);
            createCell(row, 5, cl.getRemboursementsSante(),              numStyle);
            createCell(row, 6, cl.getTauxUtilisation(),                  pctStyle);

            // ── Colonne H : Ratio Remboursement/Cotisation (formule) ──────
            // Démontre : setCellFormula, gestion division par zéro avec IF
            Cell ratioCell = row.createCell(7);
            ratioCell.setCellFormula("IF(E%d=0,0,F%d/E%d)".formatted(excelRow, excelRow, excelRow));
            ratioCell.setCellStyle(pctStyle);

            // ── Colonne I : Statut (formule IF imbriquée) ─────────────────
            Cell statutCell = row.createCell(8);
            statutCell.setCellFormula(
                "IF(H%d>0.8,\"✓ Rentable\",IF(H%d>0.5,\"~ Moyen\",\"✗ Faible\"))"
                        .formatted(excelRow, excelRow));
            statutCell.setCellStyle(dataStyle);
        }

        // ── Ligne TOTAL avec formules SUM/AVERAGE ─────────────────────────
        if (!clients.isEmpty()) {
            int totalRowIdx = startDataRow + clients.size() + 1;
            Row totalRow = sheet.createRow(totalRowIdx);
            totalRow.setHeightInPoints(22);

            CellStyle totalStyle = makeTotalStyle(wb);

            Cell labelCell = totalRow.createCell(0);
            labelCell.setCellValue("TOTAUX / MOYENNES");
            labelCell.setCellStyle(totalStyle);
            sheet.addMergedRegion(new CellRangeAddress(totalRowIdx, totalRowIdx, 0, 3));

            int firstData = startDataRow + 1;
            int lastData  = startDataRow + clients.size();

            // SUM cotisations
            Cell sumCot = totalRow.createCell(4);
            sumCot.setCellFormula("SUM(E%d:E%d)".formatted(firstData, lastData));
            sumCot.setCellStyle(totalStyle);

            // SUM remboursements
            Cell sumRemb = totalRow.createCell(5);
            sumRemb.setCellFormula("SUM(F%d:F%d)".formatted(firstData, lastData));
            sumRemb.setCellStyle(totalStyle);

            // AVERAGE taux
            Cell avgTaux = totalRow.createCell(6);
            avgTaux.setCellFormula("AVERAGE(G%d:G%d)".formatted(firstData, lastData));
            avgTaux.setCellStyle(totalStyle);

            // AVERAGE ratio
            Cell avgRatio = totalRow.createCell(7);
            avgRatio.setCellFormula("AVERAGE(H%d:H%d)".formatted(firstData, lastData));
            avgRatio.setCellStyle(totalStyle);
        }

        // ── Mise en forme conditionnelle ───────────────────────────────────
        // Colore en vert les taux d'utilisation > 80%, en rouge < 30%
        if (!clients.isEmpty()) {
            appliquerMiseEnFormeConditionnelle(sheet, startDataRow, clients.size());
        }

        // ── Validation de données : liste déroulante pour la garantie ─────
        ajouterValidationGarantie(sheet, startDataRow, clients.size() + 10); // inclut lignes futures

        // ── Largeurs ──────────────────────────────────────────────────────
        int[] widths = {8, 18, 18, 22, 20, 22, 14, 14, 16};
        for (int c = 0; c < widths.length; c++) {
            sheet.setColumnWidth(c, widths[c] * 256);
        }
    }

    /**
     * Mise en forme conditionnelle sur la colonne Taux (col G).
     *
     * <p>Démontre {@link SheetConditionalFormatting}, {@link ConditionalFormattingRule},
     * {@link PatternFormatting} — coloration automatique selon seuils.
     */
    private void appliquerMiseEnFormeConditionnelle(XSSFSheet sheet,
                                                     int startRow, int nbRows) {
        SheetConditionalFormatting scf = sheet.getSheetConditionalFormatting();

        CellRangeAddress[] range = {
            new CellRangeAddress(startRow, startRow + nbRows - 1, 6, 6) // colonne G
        };

        // Règle 1 : taux >= 100 → rouge (sur-utilisation)
        ConditionalFormattingRule ruleRed = scf.createConditionalFormattingRule(
                ComparisonOperator.GE, "100");
        PatternFormatting pfRed = ruleRed.createPatternFormatting();
        pfRed.setFillBackgroundColor(IndexedColors.RED.getIndex());
        pfRed.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

        // Règle 2 : taux > 80 → orange
        ConditionalFormattingRule ruleOrange = scf.createConditionalFormattingRule(
                ComparisonOperator.GT, "80");
        PatternFormatting pfOrange = ruleOrange.createPatternFormatting();
        pfOrange.setFillBackgroundColor(IndexedColors.ORANGE.getIndex());
        pfOrange.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

        // Règle 3 : taux > 50 → vert clair
        ConditionalFormattingRule ruleGreen = scf.createConditionalFormattingRule(
                ComparisonOperator.GT, "50");
        PatternFormatting pfGreen = ruleGreen.createPatternFormatting();
        pfGreen.setFillBackgroundColor(IndexedColors.LIGHT_GREEN.getIndex());
        pfGreen.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

        scf.addConditionalFormatting(range, new ConditionalFormattingRule[]{ruleRed, ruleOrange, ruleGreen});
    }

    /**
     * Validation de données : liste déroulante sur la colonne Garantie (col D).
     *
     * <p>Démontre {@link DataValidation}, {@link DataValidationConstraint},
     * {@link DataValidationHelper} — restriction des valeurs saisies.
     */
    private void ajouterValidationGarantie(XSSFSheet sheet, int startRow, int endRow) {
        DataValidationHelper dvh = sheet.getDataValidationHelper();
        DataValidationConstraint constraint = dvh.createExplicitListConstraint(
                new String[]{"Essentielle", "Sante Plus", "Premium Familiale"});

        CellRangeAddressList addressList = new CellRangeAddressList(startRow, endRow, 3, 3);
        DataValidation validation = dvh.createValidation(constraint, addressList);
        validation.setShowErrorBox(true);
        validation.createErrorBox("Valeur invalide",
                "Sélectionnez : Essentielle, Sante Plus ou Premium Familiale.");
        sheet.addValidationData(validation);
    }

    // ─── Feuille synthèse ─────────────────────────────────────────────────────

    private void creerFeuilleSynthese(XSSFWorkbook wb, XSSFSheet sheet,
                                       List<StatistiquesClient> clients) {
        CellStyle headerStyle = makeHeaderStyle(wb);
        CellStyle dataStyle   = makeDataStyle(wb);
        CellStyle numStyle    = makeNumStyle(wb);

        // Titre
        Row titleRow = sheet.createRow(0);
        titleRow.setHeightInPoints(30);
        Cell titleCell = titleRow.createCell(0);
        titleCell.setCellValue("Synthèse par formule de garantie");
        titleCell.setCellStyle(makeTitleStyle(wb));
        sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 4));

        // En-tête synthèse
        Row hRow = sheet.createRow(2);
        String[] shHeaders = {"Garantie", "Nb Adhérents", "Cot. Totale (€)", "Remb. Total (€)", "Taux Moyen (%)"};
        for (int c = 0; c < shHeaders.length; c++) {
            Cell cell = hRow.createCell(c);
            cell.setCellValue(shHeaders[c]);
            cell.setCellStyle(headerStyle);
        }

        String[] garanties = {"Essentielle", "Sante Plus", "Premium Familiale"};
        int rowIdx = 3;
        for (String g : garanties) {
            long count = clients.stream().filter(cl -> cl.getGarantiePrincipale().equals(g)).count();
            double cotTot = clients.stream().filter(cl -> cl.getGarantiePrincipale().equals(g))
                                   .mapToDouble(StatistiquesClient::getCotisationAnnuelle).sum();
            double rembTot = clients.stream().filter(cl -> cl.getGarantiePrincipale().equals(g))
                                    .mapToDouble(StatistiquesClient::getRemboursementsSante).sum();
            double tauxMoy = clients.stream().filter(cl -> cl.getGarantiePrincipale().equals(g))
                                    .mapToDouble(StatistiquesClient::getTauxUtilisation).average().orElse(0);

            Row row = sheet.createRow(rowIdx++);
            row.setHeightInPoints(20);
            createCell(row, 0, g,      dataStyle);
            createCell(row, 1, count,  numStyle);
            createCell(row, 2, cotTot, numStyle);
            createCell(row, 3, rembTot, numStyle);
            createCell(row, 4, tauxMoy, numStyle);
        }

        int[] widths = {24, 18, 22, 22, 18};
        for (int c = 0; c < widths.length; c++) sheet.setColumnWidth(c, widths[c] * 256);
    }

    // ─── Feuille guide ────────────────────────────────────────────────────────

    private void creerFeuilleGuide(XSSFWorkbook wb, XSSFSheet sheet) {
        CellStyle headerStyle = makeHeaderStyle(wb);
        CellStyle dataStyle   = makeDataStyle(wb);

        Row title = sheet.createRow(0);
        title.setHeightInPoints(28);
        Cell tc = title.createCell(0);
        tc.setCellValue("Guide des APIs Apache POI utilisées dans ce classeur");
        tc.setCellStyle(makeTitleStyle(wb));
        sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 2));

        Row hRow = sheet.createRow(2);
        for (int c = 0; c < 3; c++) {
            Cell cell = hRow.createCell(c);
            cell.setCellStyle(headerStyle);
        }
        hRow.getCell(0).setCellValue("API POI");
        hRow.getCell(1).setCellValue("Usage dans ce fichier");
        hRow.getCell(2).setCellValue("Feuille");

        String[][] guide = {
            {"Cell.setCellFormula()",       "Formules SUM, AVERAGE, IF imbriquées, IF+ratio", "Adhérents"},
            {"SheetConditionalFormatting",  "Coloration auto taux (vert/orange/rouge)",       "Adhérents"},
            {"DataValidation",              "Liste déroulante colonne Garantie",               "Adhérents"},
            {"Sheet.createFreezePane()",    "Gel de la 1ère ligne (navigation grands datasets)","Adhérents"},
            {"Sheet.setAutoFilter()",       "Filtres sur toutes les colonnes",                 "Adhérents"},
            {"CellRangeAddress + merge",    "Fusion de cellules titre",                        "Synthèse"},
            {"XSSFWorkbook multi-sheets",   "Plusieurs onglets dans un même fichier",          "Global"},
        };

        for (int i = 0; i < guide.length; i++) {
            Row row = sheet.createRow(3 + i);
            row.setHeightInPoints(20);
            for (int c = 0; c < 3; c++) {
                Cell cell = row.createCell(c);
                cell.setCellValue(guide[i][c]);
                cell.setCellStyle(dataStyle);
            }
        }

        sheet.setColumnWidth(0, 35 * 256);
        sheet.setColumnWidth(1, 50 * 256);
        sheet.setColumnWidth(2, 16 * 256);
    }

    // ─── Factories de styles ──────────────────────────────────────────────────

    private CellStyle makeTitleStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        XSSFFont f = wb.createFont();
        f.setBold(true); f.setFontHeightInPoints((short) 14);
        f.setColor(IndexedColors.WHITE.getIndex());
        s.setFont(f);
        s.setFillForegroundColor(IndexedColors.ROYAL_BLUE.getIndex());
        s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        return s;
    }

    private CellStyle makeHeaderStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        XSSFFont f = wb.createFont();
        f.setBold(true); f.setColor(IndexedColors.WHITE.getIndex());
        s.setFont(f);
        s.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
        s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        applyBorder(s);
        return s;
    }

    private CellStyle makeDataStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        applyBorder(s);
        return s;
    }

    private CellStyle makeNumStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        s.setAlignment(HorizontalAlignment.RIGHT);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
        applyBorder(s);
        return s;
    }

    private CellStyle makeFormulaStyle(XSSFWorkbook wb) {
        CellStyle s = makeNumStyle(wb);
        XSSFFont f = wb.createFont();
        f.setItalic(true);
        f.setColor(IndexedColors.DARK_GREEN.getIndex());
        s.setFont(f);
        return s;
    }

    private CellStyle makePctStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setDataFormat(wb.createDataFormat().getFormat("0.00"));
        applyBorder(s);
        return s;
    }

    private CellStyle makeTotalStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        XSSFFont f = wb.createFont();
        f.setBold(true); f.setColor(IndexedColors.WHITE.getIndex());
        s.setFont(f);
        s.setFillForegroundColor(IndexedColors.DARK_TEAL.getIndex());
        s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
        applyBorder(s);
        return s;
    }

    private void applyBorder(CellStyle s) {
        s.setBorderTop(BorderStyle.THIN); s.setBorderBottom(BorderStyle.THIN);
        s.setBorderLeft(BorderStyle.THIN); s.setBorderRight(BorderStyle.THIN);
    }

    private void createCell(Row row, int col, String value, CellStyle style) {
        Cell c = row.createCell(col); c.setCellValue(value); c.setCellStyle(style);
    }

    private void createCell(Row row, int col, double value, CellStyle style) {
        Cell c = row.createCell(col); c.setCellValue(value); c.setCellStyle(style);
    }
}




