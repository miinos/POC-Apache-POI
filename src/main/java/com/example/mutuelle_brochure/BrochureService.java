package com.example.mutuelle_brochure;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.xssf.usermodel.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.awt.geom.Rectangle2D;
import java.io.ByteArrayOutputStream;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

/**
 * Service principal de génération des brochures Apache POI.
 *
 * <h2>POI APIs démontrées</h2>
 * <ul>
 *   <li>{@link XMLSlideShow} / XSLF — création et manipulation de présentations PPTX</li>
 *   <li>{@link XDDFChartData} — graphiques natifs PPTX (BAR, RADAR) éditables dans PowerPoint</li>
 *   <li>{@link XSSFWorkbook} — classeurs Excel avec styles, bordures, formats numériques</li>
 *   <li>Merge cells via {@link CellRangeAddress}</li>
 * </ul>
 *
 * <h2>Null Safety</h2>
 * Ce service est dans un package {@code @NullMarked}. Les paramètres et retours
 * sont non-null par défaut. Les éventuels null sont gérés explicitement.
 */
@Service
public class BrochureService {

    private static final Logger log = LoggerFactory.getLogger(BrochureService.class);

    // =========================================================================
    // PPTX — démonstration XSLF + XDDF
    // =========================================================================

    /**
     * Génère une brochure PPTX pour un client.
     *
     * <p><strong>POI APIs utilisées :</strong>
     * <ul>
     *   <li>{@link XMLSlideShow} — ouverture d'un template existant</li>
     *   <li>{@link XSLFTextShape} — remplacement de placeholders dans les runs de texte</li>
     *   <li>{@link XDDFBarChartData} — graphique en barres natif (slide 2)</li>
     *   <li>{@link XDDFRadarChartData} — graphique radar natif (slide 3)</li>
     * </ul>
     */
    public byte[] genererBrochurePptx(StatistiquesClient client) throws IOException {
        try (FileInputStream fis = new FileInputStream(InitialTemplateCreator.TEMPLATE_PATH);
             XMLSlideShow ppt = new XMLSlideShow(fis);
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // ── Slide 1 : remplacement des placeholders ──────────────────────
            for (XSLFSlide slide : ppt.getSlides()) {
                for (XSLFShape shape : slide.getShapes()) {
                    // Pattern-matching instanceof (Java 16+, idiome Java 25)
                    if (shape instanceof XSLFTextShape textShape) {
                        for (XSLFTextParagraph paragraph : textShape.getTextParagraphs()) {
                            for (XSLFTextRun r : paragraph.getTextRuns()) {
                                String text = r.getRawText();
                                if (text != null) {
                                    text = text.replace("[NOM]",            client.getNom())
                                               .replace("[PRENOM]",         client.getPrenom())
                                               .replace("[GARANTIE]",       client.getGarantiePrincipale())
                                               .replace("[COTISATION]",     "%.2f".formatted(client.getCotisationAnnuelle()))
                                               .replace("[REMBOURSEMENT]",  "%.2f".formatted(client.getRemboursementsSante()))
                                               .replace("[TAUX]",           "%.1f".formatted(client.getTauxUtilisation()));
                                    r.setText(text);
                                }
                            }
                        }
                    }
                }
            }

            // ── Slide 2 : graphique en barres natif ──────────────────────────
            if (ppt.getSlides().size() > 1) {
                XSLFSlide slide2 = ppt.getSlides().get(1);
                XSLFChart barChart = ppt.createChart();
                Rectangle2D barRect = new Rectangle2D.Double(
                        Units.toEMU(50), Units.toEMU(250),
                        Units.toEMU(620), Units.toEMU(280));
                barChart.setTitleText("Cotisation vs Remboursement");
                barChart.setTitleOverlay(false);

                XDDFCategoryAxis catAxis = barChart.createCategoryAxis(AxisPosition.BOTTOM);
                catAxis.setTitle("Catégorie");
                XDDFValueAxis valAxis = barChart.createValueAxis(AxisPosition.LEFT);
                valAxis.setTitle("Euros (€)");

                XDDFChartData barData = barChart.createData(ChartTypes.BAR, catAxis, valAxis);
                ((XDDFBarChartData) barData).setBarDirection(BarDirection.COL);

                String[] barCategories = {"Cotisation", "Remboursements"};
                double[] barValues = {client.getCotisationAnnuelle(), client.getRemboursementsSante()};

                // ⚠️ Ne PAS fermer barWb ici (try-with-resources interdit) :
                // POI conserve une référence interne et l'écrit lors de ppt.write().
                // Fermer le workbook avant ppt.write() provoque "document seems to have been closed already".
                XSSFWorkbook barWb = new XSSFWorkbook();
                XSSFSheet barSheet = barWb.createSheet("Sheet1");
                barSheet.createRow(0).createCell(1).setCellValue("Montant (€)");
                for (int i = 0; i < barCategories.length; i++) {
                    Row row = barSheet.createRow(i + 1);
                    row.createCell(0).setCellValue(barCategories[i]);
                    row.createCell(1).setCellValue(barValues[i]);
                }
                XDDFDataSource<String> catDS = XDDFDataSourcesFactory.fromStringCellRange(barSheet, new CellRangeAddress(1, 2, 0, 0));
                XDDFNumericalDataSource<Double> valDS = XDDFDataSourcesFactory.fromNumericCellRange(barSheet, new CellRangeAddress(1, 2, 1, 1));
                XDDFChartData.Series barSeries = barData.addSeries(catDS, valDS);
                barSeries.setTitle("Montant (€)", new CellReference(barSheet.getSheetName(), 0, 1, true, true));
                barChart.plot(barData);
                barChart.setWorkbook(barWb);
                slide2.addChart(barChart, barRect);
            }

            // ── Slide 3 : graphique radar natif ─────────────────────────────
            if (ppt.getSlides().size() > 2) {
                XSLFSlide slide3 = ppt.getSlides().get(2);

                // Suppression du placeholder [RADAR_CHART]
                List<XSLFShape> toRemove = new ArrayList<>();
                for (XSLFShape shape : slide3.getShapes()) {
                    if (shape instanceof XSLFTextShape ts && ts.getText() != null
                            && ts.getText().contains("[RADAR_CHART]")) {
                        toRemove.add(shape);
                    }
                }
                toRemove.forEach(slide3::removeShape);

                XSLFChart radarChart = ppt.createChart();
                Rectangle2D radarRect = new Rectangle2D.Double(
                        Units.toEMU(60), Units.toEMU(100),
                        Units.toEMU(600), Units.toEMU(420));
                radarChart.setTitleText("Profil Couverture — %s %s".formatted(client.getPrenom(), client.getNom()));
                radarChart.setTitleOverlay(false);

                XDDFCategoryAxis radarCatAxis = radarChart.createCategoryAxis(AxisPosition.BOTTOM);
                XDDFValueAxis radarValAxis = radarChart.createValueAxis(AxisPosition.LEFT);
                radarValAxis.setMaximum(100.0);
                radarValAxis.setMinimum(0.0);

                XDDFChartData radarData = radarChart.createData(ChartTypes.RADAR, radarCatAxis, radarValAxis);
                ((XDDFRadarChartData) radarData).setStyle(RadarStyle.FILLED);

                String[] radarCategories = {"Cotisation", "Remboursements", "Taux Utilisation", "Satisfaction", "Couverture"};
                double normCotisation = Math.min(client.getCotisationAnnuelle() / 20.0, 100);
                double normRemb       = Math.min(client.getRemboursementsSante()  / 20.0, 100);
                double normTaux       = Math.min(client.getTauxUtilisation(), 100);
                double satisfaction   = client.getCotisationAnnuelle() > 0
                        ? Math.min(client.getRemboursementsSante() / client.getCotisationAnnuelle() * 50, 100) : 0;
                // Switch expression (Java 14+)
                double couverture = switch (client.getGarantiePrincipale()) {
                    case "Premium Familiale" -> 90;
                    case "Sante Plus"        -> 65;
                    case "Essentielle"       -> 40;
                    default                  -> 50;
                };
                double[] radarValues = {normCotisation, normRemb, normTaux, satisfaction, couverture};

                // ⚠️ Même raison : ne pas fermer radarWb avant ppt.write()
                XSSFWorkbook radarWb = new XSSFWorkbook();
                XSSFSheet radarSheet = radarWb.createSheet("Sheet1");
                radarSheet.createRow(0).createCell(1).setCellValue(client.getPrenom() + " " + client.getNom());
                for (int i = 0; i < radarCategories.length; i++) {
                    Row row = radarSheet.createRow(i + 1);
                    row.createCell(0).setCellValue(radarCategories[i]);
                    row.createCell(1).setCellValue(radarValues[i]);
                }
                XDDFDataSource<String> radarCatDS = XDDFDataSourcesFactory.fromStringCellRange(radarSheet, new CellRangeAddress(1, 5, 0, 0));
                XDDFNumericalDataSource<Double> radarValDS = XDDFDataSourcesFactory.fromNumericCellRange(radarSheet, new CellRangeAddress(1, 5, 1, 1));
                XDDFChartData.Series radarSeries = radarData.addSeries(radarCatDS, radarValDS);
                radarSeries.setTitle(client.getPrenom() + " " + client.getNom(),
                        new CellReference(radarSheet.getSheetName(), 0, 1, true, true));
                radarChart.plot(radarData);
                radarChart.setWorkbook(radarWb);
                slide3.addChart(radarChart, radarRect);
            }

            ppt.write(out);
            return out.toByteArray();
        }
    }

    // =========================================================================
    // XLSX — Client unique
    // =========================================================================

    /**
     * Génère un classeur XLSX pour un seul client.
     *
     * <p><strong>POI APIs utilisées :</strong>
     * <ul>
     *   <li>{@link XSSFWorkbook} — création du classeur</li>
     *   <li>{@link CellStyle} avec {@link org.apache.poi.ss.usermodel.FillPatternType} — mise en forme</li>
     *   <li>{@link CellRangeAddress} — fusion de cellules pour le titre</li>
     * </ul>
     */
    public byte[] genererBrochureXlsx(StatistiquesClient client) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            XSSFSheet sheet = workbook.createSheet("Adhérents");
            CellStyle titleStyle  = makeTitleStyle(workbook);
            CellStyle headerStyle = makeHeaderStyle(workbook);
            CellStyle dataStyle   = makeDataStyle(workbook);
            CellStyle numStyle    = makeNumStyle(workbook);

            Row titleRow = sheet.createRow(0);
            titleRow.setHeightInPoints(28);
            Cell titleCell = titleRow.createCell(0);
            titleCell.setCellValue("Bilan Annuel Mutuelle — %s %s".formatted(client.getPrenom(), client.getNom()));
            titleCell.setCellStyle(titleStyle);
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 6));

            writeHeaders(sheet, headerStyle, 1);
            writeClientRow(sheet, client, dataStyle, numStyle, 2);
            autoSizeColumns(sheet);

            workbook.write(out);
            return out.toByteArray();
        }
    }

    // =========================================================================
    // XLSX — Tous les clients (export global)
    // =========================================================================

    public byte[] genererBrochureXlsxMulti(List<StatistiquesClient> clients) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            XSSFSheet sheet = workbook.createSheet("Adhérents");
            CellStyle headerStyle = makeHeaderStyle(workbook);
            CellStyle dataStyle   = makeDataStyle(workbook);
            CellStyle numStyle    = makeNumStyle(workbook);

            writeHeaders(sheet, headerStyle, 0);
            int rowIdx = 1;
            for (StatistiquesClient client : clients) {
                writeClientRow(sheet, client, dataStyle, numStyle, rowIdx++);
            }
            autoSizeColumns(sheet);

            workbook.write(out);
            return out.toByteArray();
        }
    }

    // =========================================================================
    // Helpers XLSX
    // =========================================================================

    private void writeHeaders(XSSFSheet sheet, CellStyle style, int rowNum) {
        String[] headers = {"ID", "Nom", "Prénom", "Garantie",
                "Cotisation Annuelle (€)", "Remboursements (€)", "Taux Utilisation (%)"};
        Row row = sheet.createRow(rowNum);
        row.setHeightInPoints(22);
        for (int i = 0; i < headers.length; i++) {
            Cell cell = row.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(style);
        }
    }

    private void writeClientRow(XSSFSheet sheet, StatistiquesClient client,
                                 CellStyle dataStyle, CellStyle numStyle, int rowNum) {
        Row row = sheet.createRow(rowNum);
        row.setHeightInPoints(20);
        Long id = client.getId();
        setCell(row, 0, id != null ? id.doubleValue() : 0, numStyle);
        setCell(row, 1, client.getNom(),                 dataStyle);
        setCell(row, 2, client.getPrenom(),               dataStyle);
        setCell(row, 3, client.getGarantiePrincipale(),  dataStyle);
        setCell(row, 4, client.getCotisationAnnuelle(),  numStyle);
        setCell(row, 5, client.getRemboursementsSante(), numStyle);
        setCell(row, 6, client.getTauxUtilisation(),      numStyle);
    }

    private void autoSizeColumns(XSSFSheet sheet) {
        int[] colWidths = {8, 16, 16, 20, 24, 22, 22};
        for (int i = 0; i < colWidths.length; i++) {
            sheet.setColumnWidth(i, colWidths[i] * 256);
        }
    }

    private void setCell(Row row, int col, String value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private void setCell(Row row, int col, double value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private CellStyle makeTitleStyle(XSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        XSSFFont f = wb.createFont();
        f.setBold(true);
        f.setFontHeightInPoints((short) 14);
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
        f.setBold(true);
        f.setColor(IndexedColors.WHITE.getIndex());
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
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
        applyBorder(s);
        return s;
    }

    private void applyBorder(CellStyle s) {
        s.setBorderTop(BorderStyle.THIN);
        s.setBorderBottom(BorderStyle.THIN);
        s.setBorderLeft(BorderStyle.THIN);
        s.setBorderRight(BorderStyle.THIN);
    }
}

