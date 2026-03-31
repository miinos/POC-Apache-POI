package com.example.mutuelle_brochure;

import org.apache.poi.sl.usermodel.PictureData;
import org.apache.poi.xslf.usermodel.*;
import org.jfree.chart.ChartFactory;
import org.jfree.chart.JFreeChart;
import org.jfree.chart.plot.PlotOrientation;
import org.jfree.data.category.DefaultCategoryDataset;
import org.springframework.stereotype.Service;

import javax.imageio.ImageIO;
import java.awt.Color;
import java.awt.Rectangle;
import java.awt.image.BufferedImage;
import java.io.ByteArrayOutputStream;
import java.io.FileInputStream;
import java.io.IOException;

@Service
public class BrochureService {

    public byte[] genererBrochurePptx(StatistiquesClient client) throws IOException {
        try (FileInputStream fis = new FileInputStream(InitialTemplateCreator.TEMPLATE_PATH);
             XMLSlideShow ppt = new XMLSlideShow(fis);
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // Replace string placeholders in all slides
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

            // Target the 2nd slide for Table and Chart
            if (ppt.getSlides().size() > 1) {
                XSLFSlide slide2 = ppt.getSlides().get(1);

                // Add a JFreeChart (Bar Chart)
                byte[] chartImg = createChartImage(client);
                XSLFPictureData pd = ppt.addPicture(chartImg, PictureData.PictureType.PNG);
                XSLFPictureShape pic = slide2.createPicture(pd);
                pic.setAnchor(new Rectangle(50, 300, 350, 220));

                // Add an Apache POI XSLFTable
                XSLFTable table = slide2.createTable();
                table.setAnchor(new Rectangle(430, 300, 300, 150));

                // Header Row
                XSLFTableRow headerRow = table.addRow();
                headerRow.setHeight(30);
                addCell(headerRow, "Indicateur", true, Color.LIGHT_GRAY);
                addCell(headerRow, "Montant", true, Color.LIGHT_GRAY);

                // Data Rows
                XSLFTableRow row1 = table.addRow();
                addCell(row1, "Cotisation", false, Color.WHITE);
                addCell(row1, String.format("%.2f €", client.getCotisationAnnuelle()), false, Color.WHITE);

                XSLFTableRow row2 = table.addRow();
                addCell(row2, "Remboursement", false, Color.WHITE);
                addCell(row2, String.format("%.2f €", client.getRemboursementsSante()), false, Color.WHITE);
                
                // Adjust columns
                table.setColumnWidth(0, 150);
                table.setColumnWidth(1, 150);
            }

            ppt.write(out);
            return out.toByteArray();
        }
    }

    private void addCell(XSLFTableRow row, String text, boolean bold, Color bgColor) {
        XSLFTableCell cell = row.addCell();
        XSLFTextParagraph p = cell.addNewTextParagraph();
        XSLFTextRun r = p.addNewTextRun();
        r.setText(text);
        r.setBold(bold);
        cell.setFillColor(bgColor);
        
        // Setup borders
        cell.setBorderWidth(org.apache.poi.sl.usermodel.TableCell.BorderEdge.bottom, 1.0);
        cell.setBorderWidth(org.apache.poi.sl.usermodel.TableCell.BorderEdge.top, 1.0);
        cell.setBorderWidth(org.apache.poi.sl.usermodel.TableCell.BorderEdge.left, 1.0);
        cell.setBorderWidth(org.apache.poi.sl.usermodel.TableCell.BorderEdge.right, 1.0);
        cell.setBorderColor(org.apache.poi.sl.usermodel.TableCell.BorderEdge.bottom, Color.BLACK);
        cell.setBorderColor(org.apache.poi.sl.usermodel.TableCell.BorderEdge.top, Color.BLACK);
        cell.setBorderColor(org.apache.poi.sl.usermodel.TableCell.BorderEdge.left, Color.BLACK);
        cell.setBorderColor(org.apache.poi.sl.usermodel.TableCell.BorderEdge.right, Color.BLACK);
    }

    private byte[] createChartImage(StatistiquesClient client) throws IOException {
        DefaultCategoryDataset dataset = new DefaultCategoryDataset();
        dataset.addValue(client.getCotisationAnnuelle(), "Montant", "Cotisation");
        dataset.addValue(client.getRemboursementsSante(), "Montant", "Remboursements");

        JFreeChart barChart = ChartFactory.createBarChart(
                "Cotisation vs Remboursement",
                "Catégorie",
                "Euros (€)",
                dataset,
                PlotOrientation.VERTICAL,
                false, true, false);

        BufferedImage image = barChart.createBufferedImage(400, 300);
        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        ImageIO.write(image, "png", baos);
        return baos.toByteArray();
    }
}
