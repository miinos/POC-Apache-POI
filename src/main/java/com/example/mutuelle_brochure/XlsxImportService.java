package com.example.mutuelle_brochure;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Optional;

@Service
public class XlsxImportService {

    @Autowired
    private StatistiquesClientRepository clientRepository;

    @Autowired
    private HistoriqueModificationRepository historiqueRepository;

    public record ImportXlsxResult(int updated, int skipped, int errors, List<String> messages) {}

    /**
     * Lit un fichier XLSX (généré par l'application), compare chaque ligne avec la BDD,
     * enregistre les modifications dans l'historique et met à jour la BDD.
     *
     * Colonnes attendues (index 0-based) :
     *  0: ID  1: Nom  2: Prénom  3: Garantie  4: Cotisation  5: Remboursements  6: Taux
     */
    public ImportXlsxResult importerXlsx(MultipartFile file) {
        int updated = 0, skipped = 0, errors = 0;
        List<String> messages = new ArrayList<>();

        try (InputStream is = file.getInputStream();
             Workbook workbook = new XSSFWorkbook(is)) {

            Sheet sheet = workbook.getSheetAt(0);
            boolean firstRow = true;

            for (Row row : sheet) {
                // Skip header
                if (firstRow) {
                    firstRow = false;
                    continue;
                }

                if (row == null || isRowEmpty(row)) continue;

                try {
                    Long id = (long) getCellNumeric(row, 0);
                    String nom    = getCellString(row, 1);
                    String prenom = getCellString(row, 2);
                    String garantie      = getCellString(row, 3);
                    double cotisation    = getCellNumeric(row, 4);
                    double remboursement = getCellNumeric(row, 5);
                    double taux          = getCellNumeric(row, 6);

                    Optional<StatistiquesClient> opt = clientRepository.findById(id);
                    if (opt.isEmpty()) {
                        skipped++;
                        messages.add("ID " + id + " introuvable en BDD — ligne ignorée.");
                        continue;
                    }

                    StatistiquesClient client = opt.get();
                    String nomComplet = client.getPrenom() + " " + client.getNom();
                    boolean modifie = false;

                    // — Comparer chaque champ et enregistrer les diffs —
                    if (!client.getGarantiePrincipale().equals(garantie)) {
                        sauvegarderDiff(client.getId(), nomComplet, "garantiePrincipale",
                                client.getGarantiePrincipale(), garantie);
                        client.setGarantiePrincipale(garantie);
                        modifie = true;
                    }
                    if (Double.compare(client.getCotisationAnnuelle(), cotisation) != 0) {
                        sauvegarderDiff(client.getId(), nomComplet, "cotisationAnnuelle",
                                String.valueOf(client.getCotisationAnnuelle()), String.valueOf(cotisation));
                        client.setCotisationAnnuelle(cotisation);
                        modifie = true;
                    }
                    if (Double.compare(client.getRemboursementsSante(), remboursement) != 0) {
                        sauvegarderDiff(client.getId(), nomComplet, "remboursementsSante",
                                String.valueOf(client.getRemboursementsSante()), String.valueOf(remboursement));
                        client.setRemboursementsSante(remboursement);
                        modifie = true;
                    }
                    if (Double.compare(client.getTauxUtilisation(), taux) != 0) {
                        sauvegarderDiff(client.getId(), nomComplet, "tauxUtilisation",
                                String.valueOf(client.getTauxUtilisation()), String.valueOf(taux));
                        client.setTauxUtilisation(taux);
                        modifie = true;
                    }
                    // Nom / Prénom également trackés
                    if (!client.getNom().equals(nom)) {
                        sauvegarderDiff(client.getId(), nomComplet, "nom", client.getNom(), nom);
                        client.setNom(nom);
                        modifie = true;
                    }
                    if (!client.getPrenom().equals(prenom)) {
                        sauvegarderDiff(client.getId(), nomComplet, "prenom", client.getPrenom(), prenom);
                        client.setPrenom(prenom);
                        modifie = true;
                    }

                    if (modifie) {
                        clientRepository.save(client);
                        updated++;
                        messages.add("Modifié : " + nomComplet + " (ID " + id + ")");
                    } else {
                        skipped++;
                        messages.add("Inchangé : " + nomComplet + " (ID " + id + ")");
                    }

                } catch (Exception e) {
                    errors++;
                    messages.add("Erreur ligne " + (row.getRowNum() + 1) + " : " + e.getMessage());
                }
            }

        } catch (Exception e) {
            errors++;
            messages.add("Erreur lors de la lecture du fichier XLSX : " + e.getMessage());
        }

        return new ImportXlsxResult(updated, skipped, errors, messages);
    }

    private void sauvegarderDiff(Long clientId, String nomComplet, String champ,
                                  String ancienne, String nouvelle) {
        historiqueRepository.save(new HistoriqueModification(clientId, nomComplet, champ, ancienne, nouvelle));
    }

    private String getCellString(Row row, int col) {
        Cell cell = row.getCell(col, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        DataFormatter df = new DataFormatter();
        return df.formatCellValue(cell).trim();
    }

    private double getCellNumeric(Row row, int col) {
        Cell cell = row.getCell(col, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return 0.0;
        if (cell.getCellType() == CellType.NUMERIC) return cell.getNumericCellValue();
        try { return Double.parseDouble(cell.getStringCellValue().trim()); } catch (Exception e) { return 0.0; }
    }

    private boolean isRowEmpty(Row row) {
        for (int c = row.getFirstCellNum(); c < row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            if (cell != null && cell.getCellType() != CellType.BLANK) return false;
        }
        return true;
    }
}
