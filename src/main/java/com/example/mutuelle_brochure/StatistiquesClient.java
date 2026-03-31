package com.example.mutuelle_brochure;

import jakarta.persistence.Entity;
import jakarta.persistence.GeneratedValue;
import jakarta.persistence.GenerationType;
import jakarta.persistence.Id;

@Entity
public class StatistiquesClient {

    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private Long id;

    private String nom;
    private String prenom;
    private Double cotisationAnnuelle;
    private Double remboursementsSante;
    private Double tauxUtilisation;
    private String garantiePrincipale;

    // Constructors
    public StatistiquesClient() {
    }

    public StatistiquesClient(String nom, String prenom, Double cotisationAnnuelle, Double remboursementsSante, Double tauxUtilisation, String garantiePrincipale) {
        this.nom = nom;
        this.prenom = prenom;
        this.cotisationAnnuelle = cotisationAnnuelle;
        this.remboursementsSante = remboursementsSante;
        this.tauxUtilisation = tauxUtilisation;
        this.garantiePrincipale = garantiePrincipale;
    }

    // Getters and Setters
    public Long getId() {
        return id;
    }

    public void setId(Long id) {
        this.id = id;
    }

    public String getNom() {
        return nom;
    }

    public void setNom(String nom) {
        this.nom = nom;
    }

    public String getPrenom() {
        return prenom;
    }

    public void setPrenom(String prenom) {
        this.prenom = prenom;
    }

    public Double getCotisationAnnuelle() {
        return cotisationAnnuelle;
    }

    public void setCotisationAnnuelle(Double cotisationAnnuelle) {
        this.cotisationAnnuelle = cotisationAnnuelle;
    }

    public Double getRemboursementsSante() {
        return remboursementsSante;
    }

    public void setRemboursementsSante(Double remboursementsSante) {
        this.remboursementsSante = remboursementsSante;
    }

    public Double getTauxUtilisation() {
        return tauxUtilisation;
    }

    public void setTauxUtilisation(Double tauxUtilisation) {
        this.tauxUtilisation = tauxUtilisation;
    }

    public String getGarantiePrincipale() {
        return garantiePrincipale;
    }

    public void setGarantiePrincipale(String garantiePrincipale) {
        this.garantiePrincipale = garantiePrincipale;
    }
}
