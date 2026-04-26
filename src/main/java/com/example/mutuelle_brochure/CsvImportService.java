package com.example.mutuelle_brochure;

import com.opencsv.CSVParserBuilder;
import com.opencsv.CSVReaderBuilder;
import com.opencsv.CSVReader;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;
import java.util.Optional;

@Service
public class CsvImportService {

    @Autowired
    private StatistiquesClientRepository clientRepository;

    public record ImportResult(int created, int updated, int errors, List<String> messages) {}

    /**
     * Parse et importe un fichier CSV dans la BDD.
     * Format attendu (séparateur ";") :
     *   nom;prenom;cotisationAnnuelle;remboursementsSante;tauxUtilisation;garantiePrincipale
     */
    public ImportResult importerCsv(MultipartFile file) {
        int created = 0, updated = 0, errors = 0;
        List<String> messages = new ArrayList<>();

        try (CSVReader reader = new CSVReaderBuilder(
                new InputStreamReader(file.getInputStream(), StandardCharsets.UTF_8))
                .withCSVParser(new CSVParserBuilder().withSeparator(';').build())
                .build()) {

            String[] line;
            int lineNumber = 0;

            while ((line = reader.readNext()) != null) {
                lineNumber++;

                // Skip header
                if (lineNumber == 1 && line[0].trim().equalsIgnoreCase("nom")) {
                    continue;
                }

                if (line.length < 6) {
                    errors++;
                    messages.add("Ligne " + lineNumber + " ignorée : nombre de colonnes insuffisant (" + line.length + "/6).");
                    continue;
                }

                try {
                    String nom    = line[0].trim();
                    String prenom = line[1].trim();
                    double cotisation    = Double.parseDouble(line[2].trim());
                    double remboursement = Double.parseDouble(line[3].trim());
                    double taux          = Double.parseDouble(line[4].trim());
                    String garantie      = line[5].trim();

                    // Upsert : cherche par nom+prénom
                    Optional<StatistiquesClient> existing = clientRepository
                            .findByNomIgnoreCaseAndPrenomIgnoreCase(nom, prenom);

                    if (existing.isPresent()) {
                        StatistiquesClient c = existing.get();
                        c.setCotisationAnnuelle(cotisation);
                        c.setRemboursementsSante(remboursement);
                        c.setTauxUtilisation(taux);
                        c.setGarantiePrincipale(garantie);
                        clientRepository.save(c);
                        updated++;
                        messages.add("Mis à jour : " + prenom + " " + nom);
                    } else {
                        StatistiquesClient c = new StatistiquesClient(nom, prenom, cotisation, remboursement, taux, garantie);
                        clientRepository.save(c);
                        created++;
                        messages.add("Créé : " + prenom + " " + nom);
                    }
                } catch (NumberFormatException e) {
                    errors++;
                    messages.add("Ligne " + lineNumber + " ignorée : valeur numérique invalide (" + e.getMessage() + ").");
                }
            }
        } catch (Exception e) {
            messages.add("Erreur lors de la lecture du fichier : " + e.getMessage());
            errors++;
        }

        return new ImportResult(created, updated, errors, messages);
    }
}
