package com.example.mutuelle_brochure;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PathVariable;

@Controller
public class BrochureController {

    @Autowired
    private StatistiquesClientRepository repository;

    @Autowired
    private BrochureService brochureService;

    @GetMapping("/")
    public String index(Model model) {
        model.addAttribute("clients", repository.findAll());
        return "index";
    }

    @GetMapping("/api/brochure/generate/{id}")
    public ResponseEntity<byte[]> generateBrochure(@PathVariable Long id) {
        return repository.findById(id).map(client -> {
            try {
                byte[] pptxBytes = brochureService.genererBrochurePptx(client);
                return ResponseEntity.ok()
                        .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"Brochure_" + client.getNom() + "_" + client.getPrenom() + ".pptx\"")
                        .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                        .body(pptxBytes);
            } catch (Exception e) {
                e.printStackTrace();
                return ResponseEntity.internalServerError().<byte[]>build();
            }
        }).orElse(ResponseEntity.notFound().build());
    }
}
