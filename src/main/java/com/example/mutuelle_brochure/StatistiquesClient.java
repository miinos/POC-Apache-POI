package com.example.mutuelle_brochure;

import jakarta.persistence.*;
import jakarta.validation.constraints.NotBlank;
import jakarta.validation.constraints.NotNull;
import jakarta.validation.constraints.PositiveOrZero;
import org.jspecify.annotations.Nullable;

import java.util.Objects;

/**
 * Entité JPA représentant les statistiques d'un adhérent.
 *
 * <p><strong>Null Safety :</strong> Ce type est dans un package {@code @NullMarked}.
 * Tous les champs sont non-null sauf ceux explicitement annotés {@code @Nullable}.
 * Les colonnes numériques utilisent des primitifs ({@code double}) pour éviter tout NPE.
 */
@Entity
@Table(name = "statistiques_client")
public class StatistiquesClient {

    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private @Nullable Long id; // null avant persistance

    @NotBlank
    @Column(nullable = false)
    private String nom = "";

    @NotBlank
    @Column(nullable = false)
    private String prenom = "";

    /** Cotisation en euros. Primitive pour éviter les NPE. */
    @NotNull
    @PositiveOrZero
    @Column(nullable = false)
    private double cotisationAnnuelle;

    @NotNull
    @PositiveOrZero
    @Column(nullable = false)
    private double remboursementsSante;

    @NotNull
    @PositiveOrZero
    @Column(nullable = false)
    private double tauxUtilisation;

    @NotBlank
    @Column(nullable = false)
    private String garantiePrincipale = "";

    // ─── Constructeurs ────────────────────────────────────────────────────────

    public StatistiquesClient() {}

    public StatistiquesClient(String nom, String prenom,
                               double cotisationAnnuelle, double remboursementsSante,
                               double tauxUtilisation, String garantiePrincipale) {
        this.nom = nom;
        this.prenom = prenom;
        this.cotisationAnnuelle = cotisationAnnuelle;
        this.remboursementsSante = remboursementsSante;
        this.tauxUtilisation = tauxUtilisation;
        this.garantiePrincipale = garantiePrincipale;
    }

    // ─── Getters & Setters ────────────────────────────────────────────────────

    public @Nullable Long getId() { return id; }
    public void setId(@Nullable Long id) { this.id = id; }

    public String getNom() { return nom; }
    public void setNom(String nom) { this.nom = nom; }

    public String getPrenom() { return prenom; }
    public void setPrenom(String prenom) { this.prenom = prenom; }

    public double getCotisationAnnuelle() { return cotisationAnnuelle; }
    public void setCotisationAnnuelle(double cotisationAnnuelle) { this.cotisationAnnuelle = cotisationAnnuelle; }

    public double getRemboursementsSante() { return remboursementsSante; }
    public void setRemboursementsSante(double remboursementsSante) { this.remboursementsSante = remboursementsSante; }

    public double getTauxUtilisation() { return tauxUtilisation; }
    public void setTauxUtilisation(double tauxUtilisation) { this.tauxUtilisation = tauxUtilisation; }

    public String getGarantiePrincipale() { return garantiePrincipale; }
    public void setGarantiePrincipale(String garantiePrincipale) { this.garantiePrincipale = garantiePrincipale; }

    @Override
    public String toString() {
        return "StatistiquesClient{id=%d, nom='%s', prenom='%s'}".formatted(id, nom, prenom);
    }

    @Override
    public boolean equals(@Nullable Object o) {
        if (this == o) return true;
        if (!(o instanceof StatistiquesClient other)) return false;
        return Objects.equals(id, other.id);
    }

    @Override
    public int hashCode() { return Objects.hashCode(id); }
}
