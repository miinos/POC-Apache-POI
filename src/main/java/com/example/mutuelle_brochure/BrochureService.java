package com.example.mutuelle_brochure;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.xssf.usermodel.*;
import org.springframework.stereotype.Service;

import java.awt.Color;
import java.awt.geom.Rectangle2D;
import java.io.ByteArrayOutputStream;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

@Service
public class BrochureService {

    // =========================================================================
    // PPTX
    // =========================================================================

    public byte[] genererBrochurePptx(StatistiquesClient client) throws IOException {
        try (FileInputStream fis = new FileInputStream(InitialTemplateCreator.TEMPLATE_PATH);
             XMLSlideShow ppt = new XMLSlideShow(fis);
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            for (XSLFSlide slide : ppt.getSlides()) {
                for (XSLFShape shape : slide.getShapes()) {
                    if (shape instanceof XSLFTextShape) {
                        XSLFTextShape textShape = (XSLFTextShape) shape;
                        for (XSLFTextParagraph paragraph : textShape.getTextParagraphs()) {
                            for (XSLFTextRun r : paragraph.getTextRuns()) {
                                String text = r.getRawText();
                                if (text != null) {
                                    text = text.replace("[NOM]", client.getNom());
                                    text = text.replace("[PRENOM]", client.getPrenom());
                                    text = text.replace("[GARANTIE]", client.getGarantiePrincipale());
                                    text = text.replace("[COTISATION]", String.format("%.2f", client.getCotisationAnnuelle()));
                                    text = text.replace("[REMBOURSEMENT]", String.format("%.2f", client.getRemboursementsSante()));
                                    text = text.replace("[TAUX]", String.format("%.1f", client.getTauxUtilisation()));
                                    r.setText(text);
                                }
                            }
                        }
                    }
                }
            }

            if (ppt.getSlides().size() > 1) {
                XSLFSlide slide2 = ppt.getSlides().get(1);

                // Native editable bar chart
                XSLFChart barChart = ppt.createChart();
                Rectangle2D barRect = new Rectangle2D.Double(
                        Units.toEMU(50), Units.toEMU(250),
                        Units.toEMU(620), Units.toEMU(280)
                );
                barChart.setTitleText("Cotisation vs Remboursement");
                barChart.setTitleOverlay(false);

                XDDFCategoryAxis catAxis = barChart.createCategoryAxis(AxisPosition.BOTTOM);
                catAxis.setTitle("Catégorie");
                XDDFValueAxis valAxis = barChart.createValueAxis(AxisPosition.LEFT);
                valAxis.setTitle("Euros (€)");

                XDDFChartData barData = barChart.createData(ChartTypes.BAR, catAxis, valAxis);
                ((XDDFBarChartData) barData).setBarDirection(BarDirection.COL);

                String[] barCategories = {"Cotisation", "Remboursements"};
                Double[] barValues = {client.getCotisationAnnuelle(), client.getRemboursementsSante()};

                XSSFWorkbook barWb = new XSSFWorkbook();
                XSSFSheet barSheet = barWb.createSheet("Sheet1");
                Row barHeaderRow = barSheet.createRow(0);
                barHeaderRow.createCell(1).setCellValue("Montant (€)");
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

            // Slide 3: Native editable Radar / Spider chart
            if (ppt.getSlides().size() > 2) {
                XSLFSlide slide3 = ppt.getSlides().get(2);

                // Remove the [RADAR_CHART] placeholder text box
                List<XSLFShape> toRemove = new ArrayList<>();
                for (XSLFShape shape : slide3.getShapes()) {
                    if (shape instanceof XSLFTextShape) {
                        String text = ((XSLFTextShape) shape).getText();
                        if (text != null && text.contains("[RADAR_CHART]")) {
                            toRemove.add(shape);
                        }
                    }
                }
                for (XSLFShape shape : toRemove) {
                    slide3.removeShape(shape);
                }

                // Create native radar chart
                XSLFChart radarChart = ppt.createChart();
                Rectangle2D radarRect = new Rectangle2D.Double(
                        Units.toEMU(60), Units.toEMU(100),
                        Units.toEMU(600), Units.toEMU(420)
                );
                radarChart.setTitleText("Profil Couverture — " + client.getPrenom() + " " + client.getNom());
                radarChart.setTitleOverlay(false);

                XDDFCategoryAxis radarCatAxis = radarChart.createCategoryAxis(AxisPosition.BOTTOM);
                XDDFValueAxis radarValAxis = radarChart.createValueAxis(AxisPosition.LEFT);
                radarValAxis.setMaximum(100.0);
                radarValAxis.setMinimum(0.0);

                XDDFChartData radarData = radarChart.createData(ChartTypes.RADAR, radarCatAxis, radarValAxis);
                ((XDDFRadarChartData) radarData).setStyle(RadarStyle.FILLED);

                // Normalized values (0–100 scale)
                String[] radarCategories = {"Cotisation", "Remboursements", "Taux Utilisation", "Satisfaction", "Couverture"};

                double normCotisation = Math.min(client.getCotisationAnnuelle() / 20.0, 100);
                double normRemb = Math.min(client.getRemboursementsSante() / 20.0, 100);
                double normTaux = Math.min(client.getTauxUtilisation(), 100);
                double satisfaction = (client.getCotisationAnnuelle() > 0)
                        ? Math.min(client.getRemboursementsSante() / client.getCotisationAnnuelle() * 50, 100) : 0;
                double couverture = switch (client.getGarantiePrincipale()) {
                    case "Premium Familiale" -> 90;
                    case "Sante Plus" -> 65;
                    case "Essentielle" -> 40;
                    default -> 50;
                };

                Double[] radarValues = {normCotisation, normRemb, normTaux, satisfaction, couverture};

                XSSFWorkbook radarWb = new XSSFWorkbook();
                XSSFSheet radarSheet = radarWb.createSheet("Sheet1");
                Row radarHeaderRow = radarSheet.createRow(0);
                radarHeaderRow.createCell(1).setCellValue(client.getPrenom() + " " + client.getNom());
                for (int i = 0; i < radarCategories.length; i++) {
                    Row row = radarSheet.createRow(i + 1);
                    row.createCell(0).setCellValue(radarCategories[i]);
                    row.createCell(1).setCellValue(radarValues[i]);
                }

                XDDFDataSource<String> radarCatDS = XDDFDataSourcesFactory.fromStringCellRange(radarSheet, new CellRangeAddress(1, 5, 0, 0));
                XDDFNumericalDataSource<Double> radarValDS = XDDFDataSourcesFactory.fromNumericCellRange(radarSheet, new CellRangeAddress(1, 5, 1, 1));

                XDDFChartData.Series radarSeries = radarData.addSeries(radarCatDS, radarValDS);
                radarSeries.setTitle(client.getPrenom() + " " + client.getNom(), new CellReference(radarSheet.getSheetName(), 0, 1, true, true));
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

    public byte[] genererBrochureXlsx(StatistiquesClient client) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            XSSFSheet sheet = workbook.createSheet("Adhérents");

            CellStyle titleStyle = makeTitleStyle(workbook);
            CellStyle headerStyle = makeHeaderStyle(workbook);
            CellStyle dataStyle = makeDataStyle(workbook);
            CellStyle numStyle = makeNumStyle(workbook);

            // Titre fusionné
            Row titleRow = sheet.createRow(0);
            titleRow.setHeightInPoints(28);
            Cell titleCell = titleRow.createCell(0);
            titleCell.setCellValue("Bilan Annuel Mutuelle — " + client.getPrenom() + " " + client.getNom());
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
            CellStyle dataStyle = makeDataStyle(workbook);
            CellStyle numStyle = makeNumStyle(workbook);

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
        String[] headers = {"ID", "Nom", "Prénom", "Garantie", "Cotisation Annuelle (€)", "Remboursements (€)", "Taux Utilisation (%)"};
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
        setCell(row, 0, client.getId().doubleValue(), numStyle);
        setCell(row, 1, client.getNom(), dataStyle);
        setCell(row, 2, client.getPrenom(), dataStyle);
        setCell(row, 3, client.getGarantiePrincipale(), dataStyle);
        setCell(row, 4, client.getCotisationAnnuelle(), numStyle);
        setCell(row, 5, client.getRemboursementsSante(), numStyle);
        setCell(row, 6, client.getTauxUtilisation(), numStyle);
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

