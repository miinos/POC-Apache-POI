package com.example.mutuelle_brochure;

import org.apache.poi.xslf.usermodel.*;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;

import java.awt.*;
import java.io.File;
import java.io.FileOutputStream;

@Component
public class InitialTemplateCreator implements CommandLineRunner {

    public static final String TEMPLATE_PATH = "template.pptx";

    @Override
    public void run(String... args) throws Exception {
        File templateFile = new File(TEMPLATE_PATH);
        if (templateFile.exists()) {
            System.out.println("Template already exists at " + templateFile.getAbsolutePath());
            return;
        }

        System.out.println("Generating default template.pptx...");
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            // Slide 1: Title & Presentation
            XSLFSlide slide1 = ppt.createSlide();
            XSLFTextBox titleBox = slide1.createTextBox();
            titleBox.setAnchor(new java.awt.Rectangle(50, 50, 600, 100));
            XSLFTextParagraph p1 = titleBox.addNewTextParagraph();
            XSLFTextRun r1 = p1.addNewTextRun();
            r1.setText("Bilan Annuel Mutuelle");
            r1.setFontSize(44.0);
            r1.setBold(true);

            XSLFTextBox contentBox = slide1.createTextBox();
            contentBox.setAnchor(new java.awt.Rectangle(50, 200, 600, 200));
            XSLFTextParagraph p2 = contentBox.addNewTextParagraph();
            XSLFTextRun r2 = p2.addNewTextRun();
            r2.setText("Cher(e) [PRENOM] [NOM], \n\nVoici le résumé de votre activité de l'année passée pour votre garantie [GARANTIE].");
            r2.setFontSize(24.0);

            // Slide 2: Data placeholder (we will add tables/charts dynamically later, but let's add some text)
            XSLFSlide slide2 = ppt.createSlide();
            XSLFTextBox titleBox2 = slide2.createTextBox();
            titleBox2.setAnchor(new java.awt.Rectangle(50, 30, 600, 60));
            XSLFTextParagraph p3 = titleBox2.addNewTextParagraph();
            XSLFTextRun r3 = p3.addNewTextRun();
            r3.setText("Vos Statistiques Financières");
            r3.setFontSize(36.0);
            r3.setBold(true);

            XSLFTextBox statsBox = slide2.createTextBox();
            statsBox.setAnchor(new java.awt.Rectangle(50, 120, 600, 200));
            XSLFTextParagraph p4 = statsBox.addNewTextParagraph();
            XSLFTextRun r4 = p4.addNewTextRun();
            r4.setText("Cotisation Annuelle : [COTISATION] €\nRemboursements : [REMBOURSEMENT] €\nTaux d'utilisation : [TAUX] %");
            r4.setFontSize(24.0);
            
            // Note: We leave space below this textbox so BrochureService can append a dynamic table or chart.

            // Slide 3: Radar / Spider Chart placeholder
            XSLFSlide slide3 = ppt.createSlide();
            XSLFTextBox titleBox3 = slide3.createTextBox();
            titleBox3.setAnchor(new java.awt.Rectangle(50, 30, 620, 60));
            XSLFTextParagraph p5 = titleBox3.addNewTextParagraph();
            XSLFTextRun r5 = p5.addNewTextRun();
            r5.setText("Profil Couverture");
            r5.setFontSize(36.0);
            r5.setBold(true);

            XSLFTextBox radarPlaceholder = slide3.createTextBox();
            radarPlaceholder.setAnchor(new java.awt.Rectangle(80, 120, 560, 400));
            XSLFTextParagraph p6 = radarPlaceholder.addNewTextParagraph();
            XSLFTextRun r6 = p6.addNewTextRun();
            r6.setText("[RADAR_CHART]");
            r6.setFontSize(18.0);
            r6.setFontColor(java.awt.Color.GRAY);

            try (FileOutputStream out = new FileOutputStream(templateFile)) {
                ppt.write(out);
            }
        }
        System.out.println("Template generated successfully.");
    }
}
