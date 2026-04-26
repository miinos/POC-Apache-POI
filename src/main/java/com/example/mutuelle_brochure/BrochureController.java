package com.example.mutuelle_brochure;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.servlet.mvc.support.RedirectAttributes;

import java.util.List;

/**
 * Contrôleur principal de l'application Mutuelle Brochure POC.
 *
 * <h2>Injection par constructeur (Spring Boot 4 / Spring Framework 7)</h2>
 * <p>L'injection par constructeur est la méthode recommandée depuis Spring 4.3+ :
 * elle rend les dépendances explicites, facilite les tests unitaires (pas de mocks
 * de contexte Spring), et garantit l'immutabilité des champs ({@code final}).
 *
 * <h2>Null Safety</h2>
 * <p>Ce contrôleur est dans un package {@code @NullMarked}.
 * Les exceptions (retours potentiellement null) sont annotées {@code @Nullable}.
 *
 * <h2>Endpoints disponibles</h2>
 * <ul>
 *   <li>GET  /                            — Page d'accueil (Thymeleaf)</li>
 *   <li>GET  /historique                  — Historique des modifications</li>
 *   <li>GET  /api/brochure/generate/{id}  — Export PPTX (XSLF + XDDF charts)</li>
 *   <li>GET  /api/brochure/generate-xlsx/{id} — Export XLSX client unique</li>
 *   <li>GET  /api/brochure/export-xlsx    — Export XLSX tous clients</li>
 *   <li>GET  /api/export/docx             — Export Word DOCX (XWPF)</li>
 *   <li>GET  /api/export/xlsx-advanced    — XLSX avec formules, conditional formatting, validation</li>
 *   <li>GET  /api/export/xlsx-streaming   — XLSX streaming SXSSF (grandes volumétries)</li>
 *   <li>POST /import/csv                  — Import CSV (OpenCSV)</li>
 *   <li>POST /import/xlsx                 — Import XLSX avec diff et historique</li>
 * </ul>
 */
@Controller
public class BrochureController {

    private static final Logger log = LoggerFactory.getLogger(BrochureController.class);

    // ── Injection par constructeur (final = immutable, testable sans Spring) ──
    private final StatistiquesClientRepository    repository;
    private final HistoriqueModificationRepository historiqueRepository;
    private final BrochureService                  brochureService;
    private final CsvImportService                 csvImportService;
    private final XlsxImportService               xlsxImportService;
    private final WordExportService                wordExportService;
    private final ExcelAdvancedShowcaseService     excelAdvancedService;
    private final ExcelStreamingService            streamingService;

    public BrochureController(StatistiquesClientRepository repository,
                               HistoriqueModificationRepository historiqueRepository,
                               BrochureService brochureService,
                               CsvImportService csvImportService,
                               XlsxImportService xlsxImportService,
                               WordExportService wordExportService,
                               ExcelAdvancedShowcaseService excelAdvancedService,
                               ExcelStreamingService streamingService) {
        this.repository           = repository;
        this.historiqueRepository = historiqueRepository;
        this.brochureService      = brochureService;
        this.csvImportService     = csvImportService;
        this.xlsxImportService    = xlsxImportService;
        this.wordExportService    = wordExportService;
        this.excelAdvancedService = excelAdvancedService;
        this.streamingService     = streamingService;
    }

    // =========================================================================
    // Pages Thymeleaf
    // =========================================================================

    @GetMapping("/")
    public String index(Model model) {
        model.addAttribute("clients", repository.findAll());
        return "index";
    }

    @GetMapping("/historique")
    public String historique(Model model) {
        model.addAttribute("entrées", historiqueRepository.findAll());
        return "historique";
    }

    // =========================================================================
    // Génération PPTX — XSLF + XDDF charts
    // =========================================================================

    @GetMapping("/api/brochure/generate/{id}")
    public ResponseEntity<byte[]> generateBrochure(@PathVariable Long id) {
        return repository.findById(id).map(client -> {
            try {
                byte[] bytes = brochureService.genererBrochurePptx(client);
                return ResponseEntity.ok()
                        .header(HttpHeaders.CONTENT_DISPOSITION,
                                "attachment; filename=\"Brochure_%s_%s.pptx\""
                                        .formatted(client.getNom(), client.getPrenom()))
                        .contentType(MediaType.parseMediaType(
                                "application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                        .body(bytes);
            } catch (Exception e) {
                log.error("Erreur génération PPTX pour client {}", id, e);
                return ResponseEntity.internalServerError().<byte[]>build();
            }
        }).orElse(ResponseEntity.notFound().build());
    }

    // =========================================================================
    // Génération XLSX — client unique
    // =========================================================================

    @GetMapping("/api/brochure/generate-xlsx/{id}")
    public ResponseEntity<byte[]> generateBrochureXlsx(@PathVariable Long id) {
        return repository.findById(id).map(client -> {
            try {
                byte[] bytes = brochureService.genererBrochureXlsx(client);
                return ResponseEntity.ok()
                        .header(HttpHeaders.CONTENT_DISPOSITION,
                                "attachment; filename=\"Brochure_%s_%s.xlsx\""
                                        .formatted(client.getNom(), client.getPrenom()))
                        .contentType(MediaType.parseMediaType(
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                        .body(bytes);
            } catch (Exception e) {
                log.error("Erreur génération XLSX pour client {}", id, e);
                return ResponseEntity.internalServerError().<byte[]>build();
            }
        }).orElse(ResponseEntity.notFound().build());
    }

    // =========================================================================
    // Export XLSX global (tous les clients)
    // =========================================================================

    @GetMapping("/api/brochure/export-xlsx")
    public ResponseEntity<byte[]> exportAllXlsx() {
        try {
            List<StatistiquesClient> clients = repository.findAll();
            byte[] bytes = brochureService.genererBrochureXlsxMulti(clients);
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"Export_Adherents.xlsx\"")
                    .contentType(MediaType.parseMediaType(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    .body(bytes);
        } catch (Exception e) {
            log.error("Erreur export XLSX global", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    // =========================================================================
    // Export Word DOCX — XWPFDocument showcase
    // =========================================================================

    /**
     * Génère un rapport Word (.docx) avec tableau stylisé, page de garde
     * et statistiques globales.
     *
     * <p><strong>POI APIs :</strong> XWPFDocument, XWPFTable, XWPFParagraph, XWPFRun
     */
    @GetMapping("/api/export/docx")
    public ResponseEntity<byte[]> exportDocx() {
        try {
            List<StatistiquesClient> clients = repository.findAll();
            byte[] bytes = wordExportService.genererRapportWord(clients);
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"Rapport_Adherents.docx\"")
                    .contentType(MediaType.parseMediaType(
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
                    .body(bytes);
        } catch (Exception e) {
            log.error("Erreur export DOCX", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    // =========================================================================
    // Export XLSX avancé — formules, conditional formatting, data validation
    // =========================================================================

    /**
     * Génère un classeur Excel avec :
     * <ul>
     *   <li>Formules SUM, AVERAGE, IF imbriquées</li>
     *   <li>Mise en forme conditionnelle (couleurs auto selon seuils)</li>
     *   <li>Validation de données (liste déroulante)</li>
     *   <li>Freeze pane + auto-filter</li>
     *   <li>Feuille de synthèse + feuille guide POI</li>
     * </ul>
     */
    @GetMapping("/api/export/xlsx-advanced")
    public ResponseEntity<byte[]> exportXlsxAdvanced() {
        try {
            List<StatistiquesClient> clients = repository.findAll();
            byte[] bytes = excelAdvancedService.genererClasseurAvance(clients);
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"Export_Avance.xlsx\"")
                    .contentType(MediaType.parseMediaType(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    .body(bytes);
        } catch (Exception e) {
            log.error("Erreur export XLSX avancé", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    // =========================================================================
    // Export XLSX streaming — SXSSFWorkbook pour grandes volumétries
    // =========================================================================

    /**
     * Génère un export XLSX en mode streaming (SXSSFWorkbook).
     *
     * @param rows nombre de lignes à générer (défaut : 5000, max recommandé : 100000)
     */
    @GetMapping("/api/export/xlsx-streaming")
    public ResponseEntity<byte[]> exportXlsxStreaming(
            @RequestParam(defaultValue = "5000") int rows) {
        try {
            int bounded = Math.min(rows, 100_000); // sécurité
            List<StatistiquesClient> clients = repository.findAll();
            byte[] bytes = streamingService.genererGrandExport(clients, bounded);
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION,
                            "attachment; filename=\"Export_Streaming_%d_lignes.xlsx\"".formatted(bounded))
                    .contentType(MediaType.parseMediaType(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    .body(bytes);
        } catch (Exception e) {
            log.error("Erreur export XLSX streaming", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    // =========================================================================
    // Import CSV
    // =========================================================================

    @PostMapping("/import/csv")
    public String importCsv(@RequestParam("file") MultipartFile file, RedirectAttributes attrs) {
        if (file.isEmpty()) {
            attrs.addFlashAttribute("csvError", "Veuillez sélectionner un fichier CSV.");
            return "redirect:/";
        }
        CsvImportService.ImportResult result = csvImportService.importerCsv(file);
        attrs.addFlashAttribute("csvResult", result);
        return "redirect:/";
    }

    // =========================================================================
    // Import XLSX (diff + historique)
    // =========================================================================

    @PostMapping("/import/xlsx")
    public String importXlsx(@RequestParam("file") MultipartFile file, RedirectAttributes attrs) {
        if (file.isEmpty()) {
            attrs.addFlashAttribute("xlsxError", "Veuillez sélectionner un fichier XLSX.");
            return "redirect:/";
        }
        XlsxImportService.ImportXlsxResult result = xlsxImportService.importerXlsx(file);
        attrs.addFlashAttribute("xlsxResult", result);
        return "redirect:/";
    }
}
