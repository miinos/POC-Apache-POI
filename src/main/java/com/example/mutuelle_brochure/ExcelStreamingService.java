package com.example.mutuelle_brochure;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;
import java.util.Random;

/**
 * Démontre l'export de grandes volumétries de données avec l'API streaming
 * d'Apache POI : {@link SXSSFWorkbook}.
 *
 * <h2>Pourquoi SXSSFWorkbook ?</h2>
 * <p>{@link org.apache.poi.xssf.usermodel.XSSFWorkbook} charge l'intégralité du
 * classeur en mémoire (heap JVM). Pour des exports > 10 000 lignes, cela provoque
 * facilement un {@link OutOfMemoryError}. {@link SXSSFWorkbook} écrit les lignes
 * en flux et ne garde qu'une fenêtre configurable en mémoire.
 *
 * <h2>Limitations du mode streaming</h2>
 * <ul>
 *   <li>Pas d'accès en lecture aux lignes déjà flushées</li>
 *   <li>Pas de pivot table native ni de conditional formatting complexe</li>
 *   <li>Nécessite un appel à {@link SXSSFWorkbook#dispose()} pour libérer les fichiers temp</li>
 * </ul>
 *
 * <p>Endpoint : {@code GET /api/export/xlsx-streaming?rows=10000}
 */
@Service
public class ExcelStreamingService {

    private static final Logger log = LoggerFactory.getLogger(ExcelStreamingService.class);

    /**
     * Génère un classeur XLSX en mode streaming pour {@code nbRows} lignes.
     *
     * <p>Si des clients réels sont fournis, ils sont inclus en tête. Le reste
     * est généré aléatoirement pour simuler un grand volume.
     *
     * @param clients  clients réels à inclure (non-null)
     * @param nbRows   nombre total de lignes à générer (minimum = clients.size())
     * @return contenu .xlsx en bytes
     */
    public byte[] genererGrandExport(List<StatistiquesClient> clients, int nbRows) throws IOException {
        log.info("Génération SXSSF streaming : {} lignes demandées ({} clients réels)",
                nbRows, clients.size());

        int windowSize = 500; // Seules 500 lignes restent en mémoire à la fois

        // SXSSFWorkbook : wrapper streaming autour de XSSFWorkbook
        SXSSFWorkbook wb = new SXSSFWorkbook(windowSize);
        wb.setCompressTempFiles(true); // compresse les fichiers temporaires sur disque

        try (ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            SXSSFSheet sheet = wb.createSheet("Export Streaming");

            // ── En-tête (non-flushée, toujours accessible) ────────────────────
            CellStyle headerStyle = makeStreamingHeaderStyle(wb);
            String[] headers = {
                "#", "ID", "Nom", "Prénom", "Garantie",
                "Cotisation (€)", "Remboursement (€)", "Taux (%)", "Source"
            };
            Row headerRow = sheet.createRow(0);
            headerRow.setHeightInPoints(22);
            for (int c = 0; c < headers.length; c++) {
                Cell cell = headerRow.createCell(c);
                cell.setCellValue(headers[c]);
                cell.setCellStyle(headerStyle);
            }

            // Gel de la ligne d'en-tête (fonctionne en mode streaming)
            sheet.createFreezePane(0, 1);

            CellStyle dataStyle = makeStreamingDataStyle(wb);
            CellStyle numStyle  = makeStreamingNumStyle(wb);

            String[] garanties = {"Essentielle", "Sante Plus", "Premium Familiale"};
            Random rnd = new Random(42); // seed fixe pour reproductibilité

            int totalRows = Math.max(nbRows, clients.size());
            int rowIdx = 1;

            // ── Lignes clients réels ─────────────────────────────────────────
            for (StatistiquesClient cl : clients) {
                ecrireLigne(sheet, rowIdx++, rowIdx - 1, cl.getId(),
                        cl.getNom(), cl.getPrenom(), cl.getGarantiePrincipale(),
                        cl.getCotisationAnnuelle(), cl.getRemboursementsSante(),
                        cl.getTauxUtilisation(), "BDD",
                        dataStyle, numStyle);
            }

            // ── Lignes synthétiques ──────────────────────────────────────────
            String[] prenoms = {"Alice","Bob","Clara","David","Emma","Fabien","Gael","Hana"};
            String[] noms    = {"Martin","Durand","Bernard","Petit","Michel","Roux","Simon","Blanc"};

            for (int i = clients.size(); i < totalRows; i++) {
                double cot  = 600 + rnd.nextDouble() * 1800;
                double remb = cot * (0.2 + rnd.nextDouble());
                double taux = 10 + rnd.nextDouble() * 110;
                ecrireLigne(sheet, rowIdx++, i + 1, (long) (i + 1000),
                        noms[rnd.nextInt(noms.length)],
                        prenoms[rnd.nextInt(prenoms.length)],
                        garanties[rnd.nextInt(garanties.length)],
                        cot, remb, taux, "GEN",
                        dataStyle, numStyle);
            }

            log.info("SXSSF : {} lignes écrites, flush des données", rowIdx - 1);

            wb.write(out);
            return out.toByteArray();
        } finally {
            // Libération obligatoire des fichiers temporaires créés par SXSSF
            wb.dispose();
        }
    }

    private void ecrireLigne(SXSSFSheet sheet, int rowNum, int seq,
                               Object id, String nom, String prenom, String garantie,
                               double cot, double remb, double taux, String source,
                               CellStyle dataStyle, CellStyle numStyle) {
        Row row = sheet.createRow(rowNum);
        row.setHeightInPoints(18);
        createCell(row, 0, seq,     numStyle);
        createCell(row, 1, id != null ? (double)(Long)id : rowNum, numStyle);
        createCell(row, 2, nom,     dataStyle);
        createCell(row, 3, prenom,  dataStyle);
        createCell(row, 4, garantie, dataStyle);
        createCell(row, 5, cot,     numStyle);
        createCell(row, 6, remb,    numStyle);
        createCell(row, 7, taux,    numStyle);
        createCell(row, 8, source,  dataStyle);
    }

    // ─── Styles (SXSSF ne supporte pas toutes les variantes XSSFCellStyle) ───

    private CellStyle makeStreamingHeaderStyle(SXSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        Font f = wb.createFont();
        f.setBold(true);
        f.setColor(IndexedColors.WHITE.getIndex());
        s.setFont(f);
        s.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
        s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        return s;
    }

    private CellStyle makeStreamingDataStyle(SXSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        s.setAlignment(HorizontalAlignment.CENTER);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        return s;
    }

    private CellStyle makeStreamingNumStyle(SXSSFWorkbook wb) {
        CellStyle s = wb.createCellStyle();
        s.setAlignment(HorizontalAlignment.RIGHT);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
        return s;
    }

    private void createCell(Row row, int col, String value, CellStyle style) {
        Cell c = row.createCell(col); c.setCellValue(value); c.setCellStyle(style);
    }

    private void createCell(Row row, int col, double value, CellStyle style) {
        Cell c = row.createCell(col); c.setCellValue(value); c.setCellStyle(style);
    }
}



