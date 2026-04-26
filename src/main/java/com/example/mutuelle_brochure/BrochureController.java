package com.example.mutuelle_brochure;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.servlet.mvc.support.RedirectAttributes;

import java.util.List;

@Controller
public class BrochureController {

    @Autowired
    private StatistiquesClientRepository repository;

    @Autowired
    private HistoriqueModificationRepository historiqueRepository;

    @Autowired
    private BrochureService brochureService;

    @Autowired
    private CsvImportService csvImportService;

    @Autowired
    private XlsxImportService xlsxImportService;

    // =========================================================================
    // Pages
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
    // Génération PPTX
    // =========================================================================

    @GetMapping("/api/brochure/generate/{id}")
    public ResponseEntity<byte[]> generateBrochure(@PathVariable Long id) {
        return repository.findById(id).map(client -> {
            try {
                byte[] pptxBytes = brochureService.genererBrochurePptx(client);
                return ResponseEntity.ok()
                        .header(HttpHeaders.CONTENT_DISPOSITION,
                                "attachment; filename=\"Brochure_" + client.getNom() + "_" + client.getPrenom() + ".pptx\"")
                        .contentType(MediaType.parseMediaType(
                                "application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                        .body(pptxBytes);
            } catch (Exception e) {
                e.printStackTrace();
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
                byte[] xlsxBytes = brochureService.genererBrochureXlsx(client);
                return ResponseEntity.ok()
                        .header(HttpHeaders.CONTENT_DISPOSITION,
                                "attachment; filename=\"Brochure_" + client.getNom() + "_" + client.getPrenom() + ".xlsx\"")
                        .contentType(MediaType.parseMediaType(
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                        .body(xlsxBytes);
            } catch (Exception e) {
                e.printStackTrace();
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
            byte[] xlsxBytes = brochureService.genererBrochureXlsxMulti(clients);
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"Export_Adherents.xlsx\"")
                    .contentType(MediaType.parseMediaType(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    .body(xlsxBytes);
        } catch (Exception e) {
            e.printStackTrace();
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
