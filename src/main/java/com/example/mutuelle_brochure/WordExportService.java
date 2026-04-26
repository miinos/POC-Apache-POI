package com.example.mutuelle_brochure;

import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTblWidth;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.STTblWidth;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigInteger;
import java.time.LocalDate;
import java.util.List;

/**
 * Démontre la génération de documents Word (.docx) avec Apache POI XWPF.
 *
 * <h2>POI APIs démontrées</h2>
 * <ul>
 *   <li>{@link XWPFDocument} — création d'un document Word from scratch</li>
 *   <li>{@link XWPFParagraph} + {@link XWPFRun} — paragraphes et runs avec styles</li>
 *   <li>{@link XWPFTable} / {@link XWPFTableRow} / {@link XWPFTableCell} — tableaux Word</li>
 *   <li>Alignement, gras, taille police, couleur via POI</li>
 *   <li>Page de garde + en-tête de section</li>
 * </ul>
 *
 * <p>Endpoint : {@code GET /api/export/docx}
 */
@Service
public class WordExportService {

    private static final Logger log = LoggerFactory.getLogger(WordExportService.class);

    // ─── Couleurs hex POI ─────────────────────────────────────────────────────
    private static final String COLOR_HEADER_BG  = "1a3a6b"; // bleu marine
    private static final String COLOR_WHITE       = "FFFFFF";
    private static final String COLOR_ALT_ROW     = "EFF6FF"; // bleu très clair
    private static final String COLOR_TITLE       = "1a3a6b";

    /**
     * Génère un rapport Word complet listant tous les adhérents.
     *
     * @param clients liste des adhérents (non-null, peut être vide)
     * @return contenu du fichier .docx en bytes
     */
    public byte[] genererRapportWord(List<StatistiquesClient> clients) throws IOException {
        log.info("Génération rapport Word pour {} clients", clients.size());

        try (XWPFDocument doc = new XWPFDocument();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // ── Page de garde ────────────────────────────────────────────────
            ajouterPageDeGarde(doc, clients.size());

            // ── Saut de page ─────────────────────────────────────────────────
            XWPFParagraph saut = doc.createParagraph();
            saut.setPageBreak(true);

            // ── Titre de section ─────────────────────────────────────────────
            ajouterTitreChapitre(doc, "1. Liste des Adhérents");
            ajouterParagraphe(doc,
                    "Le tableau ci-dessous présente l'ensemble des adhérents avec leurs statistiques annuelles. "
                    + "Ce rapport a été généré automatiquement par Apache POI XWPFDocument.", false);

            // ── Espace ───────────────────────────────────────────────────────
            doc.createParagraph();

            // ── Tableau des adhérents ────────────────────────────────────────
            ajouterTableauAdherents(doc, clients);

            // ── Chapitre statistiques globales ───────────────────────────────
            XWPFParagraph saut2 = doc.createParagraph();
            saut2.setPageBreak(true);
            ajouterTitreChapitre(doc, "2. Statistiques Globales");
            ajouterStatistiquesGlobales(doc, clients);

            // ── Pied de document ─────────────────────────────────────────────
            doc.createParagraph();
            ajouterParagraphe(doc,
                    "Document généré le %s — Apache POI XWPFDocument — POC Mutuelle Brochure"
                            .formatted(LocalDate.now()), true);

            doc.write(out);
            return out.toByteArray();
        }
    }

    // ─── Helpers privés ───────────────────────────────────────────────────────

    private void ajouterPageDeGarde(XWPFDocument doc, int nbClients) {
        // Grand titre centré
        XWPFParagraph titre = doc.createParagraph();
        titre.setAlignment(ParagraphAlignment.CENTER);
        titre.setSpacingAfter(400);
        XWPFRun runTitre = titre.createRun();
        runTitre.setText("RAPPORT ANNUEL MUTUELLE");
        runTitre.setBold(true);
        runTitre.setFontSize(28);
        runTitre.setColor(COLOR_TITLE);
        runTitre.addBreak();
        runTitre.addBreak();

        // Sous-titre
        XWPFParagraph sousTitre = doc.createParagraph();
        sousTitre.setAlignment(ParagraphAlignment.CENTER);
        XWPFRun runSous = sousTitre.createRun();
        runSous.setText("Statistiques des Adhérents — Exercice %d".formatted(LocalDate.now().getYear()));
        runSous.setFontSize(16);
        runSous.setColor("2563eb");
        runSous.addBreak();
        runSous.addBreak();
        runSous.addBreak();

        // Nombre d'adhérents
        XWPFParagraph info = doc.createParagraph();
        info.setAlignment(ParagraphAlignment.CENTER);
        XWPFRun runInfo = info.createRun();
        runInfo.setText("Nombre d'adhérents actifs : " + nbClients);
        runInfo.setFontSize(14);
        runInfo.setBold(true);
        runInfo.addBreak();
        runInfo.setColor("16a34a");
    }

    private void ajouterTitreChapitre(XWPFDocument doc, String texte) {
        XWPFParagraph p = doc.createParagraph();
        p.setSpacingBefore(200);
        p.setSpacingAfter(120);
        XWPFRun r = p.createRun();
        r.setText(texte);
        r.setBold(true);
        r.setFontSize(16);
        r.setColor(COLOR_TITLE);
    }

    private void ajouterParagraphe(XWPFDocument doc, String texte, boolean italic) {
        XWPFParagraph p = doc.createParagraph();
        p.setSpacingAfter(100);
        XWPFRun r = p.createRun();
        r.setText(texte);
        r.setFontSize(11);
        r.setItalic(italic);
    }

    /**
     * Crée un tableau Word avec en-tête stylisée et lignes alternées.
     *
     * <p>Démontre : {@link XWPFTable}, {@link XWPFTableRow}, {@link XWPFTableCell},
     * mise en forme des cellules par couleur de fond.
     */
    private void ajouterTableauAdherents(XWPFDocument doc, List<StatistiquesClient> clients) {
        String[] entetes = {"ID", "Nom", "Prénom", "Garantie", "Cotisation (€)", "Remboursement (€)", "Taux (%)"};

        // Créer le tableau avec nbClients + 1 lignes (header + données)
        XWPFTable table = doc.createTable(clients.size() + 1, entetes.length);

        // Largeur globale
        table.getCTTbl().addNewTblPr().addNewTblW().setType(STTblWidth.DXA);
        CTTblWidth tblW = table.getCTTbl().getTblPr().getTblW();
        tblW.setW(BigInteger.valueOf(9072)); // ~16cm

        // ── En-tête ────────────────────────────────────────────────────────
        XWPFTableRow headerRow = table.getRow(0);
        for (int c = 0; c < entetes.length; c++) {
            XWPFTableCell cell = headerRow.getCell(c);
            setCellText(cell, entetes[c], true, COLOR_WHITE, COLOR_HEADER_BG);
        }

        // ── Données ────────────────────────────────────────────────────────
        for (int i = 0; i < clients.size(); i++) {
            StatistiquesClient cl = clients.get(i);
            XWPFTableRow row = table.getRow(i + 1);
            String bg = (i % 2 == 0) ? "FFFFFF" : COLOR_ALT_ROW;

            Long id = cl.getId();
            setCellText(row.getCell(0), id != null ? id.toString() : "-",      false, "555555", bg);
            setCellText(row.getCell(1), cl.getNom(),                            false, "000000", bg);
            setCellText(row.getCell(2), cl.getPrenom(),                         false, "000000", bg);
            setCellText(row.getCell(3), cl.getGarantiePrincipale(),             false, "1e40af", bg);
            setCellText(row.getCell(4), "%.2f".formatted(cl.getCotisationAnnuelle()),  false, "000000", bg);
            setCellText(row.getCell(5), "%.2f".formatted(cl.getRemboursementsSante()), false, "000000", bg);
            setCellText(row.getCell(6), "%.1f".formatted(cl.getTauxUtilisation()),     false, "000000", bg);
        }
    }

    private void ajouterStatistiquesGlobales(XWPFDocument doc, List<StatistiquesClient> clients) {
        if (clients.isEmpty()) {
            ajouterParagraphe(doc, "Aucun adhérent dans la base.", false);
            return;
        }

        double totalCotisation = clients.stream().mapToDouble(StatistiquesClient::getCotisationAnnuelle).sum();
        double totalRemb       = clients.stream().mapToDouble(StatistiquesClient::getRemboursementsSante).sum();
        double tauxMoyen       = clients.stream().mapToDouble(StatistiquesClient::getTauxUtilisation).average().orElse(0);
        double cotMoyenne      = clients.stream().mapToDouble(StatistiquesClient::getCotisationAnnuelle).average().orElse(0);

        String[][] stats = {
            {"Nombre d'adhérents",                 String.valueOf(clients.size())},
            {"Total cotisations",                  "%.2f €".formatted(totalCotisation)},
            {"Total remboursements",               "%.2f €".formatted(totalRemb)},
            {"Cotisation moyenne",                 "%.2f €".formatted(cotMoyenne)},
            {"Taux d'utilisation moyen",           "%.1f %%".formatted(tauxMoyen)},
            {"Ratio remboursement/cotisation",     "%.1f %%".formatted(totalCotisation > 0 ? totalRemb / totalCotisation * 100 : 0)},
        };

        XWPFTable table = doc.createTable(stats.length, 2);

        for (int i = 0; i < stats.length; i++) {
            XWPFTableRow row = table.getRow(i);
            String bg = (i % 2 == 0) ? "FFFFFF" : COLOR_ALT_ROW;
            setCellText(row.getCell(0), stats[i][0], true,  COLOR_TITLE, bg);
            setCellText(row.getCell(1), stats[i][1], false, "000000",    bg);
        }
    }

    /**
     * Utilitaire : définit le texte et le style d'une cellule Word.
     *
     * @param cell       cellule cible (non-null)
     * @param text       texte à écrire
     * @param bold       gras
     * @param fontColor  couleur police hex (ex: "FFFFFF")
     * @param bgColor    couleur fond hex (ex: "1a3a6b")
     */
    private void setCellText(XWPFTableCell cell, String text, boolean bold,
                              String fontColor, String bgColor) {
        cell.setColor(bgColor);
        // Vider les paragraphes existants et recréer
        if (!cell.getParagraphs().isEmpty()) {
            XWPFParagraph p = cell.getParagraphs().getFirst();
            p.setAlignment(ParagraphAlignment.CENTER);
            if (!p.getRuns().isEmpty()) {
                XWPFRun r = p.getRuns().getFirst();
                r.setText(text, 0);
                r.setBold(bold);
                r.setColor(fontColor);
                r.setFontSize(10);
            } else {
                XWPFRun r = p.createRun();
                r.setText(text);
                r.setBold(bold);
                r.setColor(fontColor);
                r.setFontSize(10);
            }
        }
    }
}

