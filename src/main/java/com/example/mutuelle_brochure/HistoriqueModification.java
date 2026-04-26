package com.example.mutuelle_brochure;

import jakarta.persistence.*;
import org.jspecify.annotations.Nullable;

import java.time.LocalDateTime;
import java.util.Objects;

/**
 * Entité traçant chaque modification d'un champ d'un {@link StatistiquesClient}.
 *
 * <p>{@code ancienneValeur} et {@code nouvelleValeur} peuvent être {@code null}
 * si le champ n'avait pas de valeur précédente (création) ou a été effacé.
 */
@Entity
@Table(name = "historique_modification")
public class HistoriqueModification {

    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private @Nullable Long id;

    @Column(nullable = false)
    private Long clientId = 0L;

    @Column(nullable = false)
    private String nomClient = "";

    @Column(nullable = false)
    private String champModifie = "";

    /** Valeur avant modification — peut être null (premier enregistrement du champ). */
    @Nullable
    @Column
    private String ancienneValeur;

    /** Nouvelle valeur — peut être null si le champ a été effacé. */
    @Nullable
    @Column
    private String nouvelleValeur;

    @Column(nullable = false)
    private LocalDateTime dateModification = LocalDateTime.now();

    // ─── Constructeurs ────────────────────────────────────────────────────────

    public HistoriqueModification() {}

    public HistoriqueModification(Long clientId, String nomClient, String champModifie,
                                   @Nullable String ancienneValeur, @Nullable String nouvelleValeur) {
        this.clientId = clientId;
        this.nomClient = nomClient;
        this.champModifie = champModifie;
        this.ancienneValeur = ancienneValeur;
        this.nouvelleValeur = nouvelleValeur;
        this.dateModification = LocalDateTime.now();
    }

    // ─── Getters & Setters ────────────────────────────────────────────────────

    public @Nullable Long getId() { return id; }
    public void setId(@Nullable Long id) { this.id = id; }

    public Long getClientId() { return clientId; }
    public void setClientId(Long clientId) { this.clientId = clientId; }

    public String getNomClient() { return nomClient; }
    public void setNomClient(String nomClient) { this.nomClient = nomClient; }

    public String getChampModifie() { return champModifie; }
    public void setChampModifie(String champModifie) { this.champModifie = champModifie; }

    public @Nullable String getAncienneValeur() { return ancienneValeur; }
    public void setAncienneValeur(@Nullable String ancienneValeur) { this.ancienneValeur = ancienneValeur; }

    public @Nullable String getNouvelleValeur() { return nouvelleValeur; }
    public void setNouvelleValeur(@Nullable String nouvelleValeur) { this.nouvelleValeur = nouvelleValeur; }

    public LocalDateTime getDateModification() { return dateModification; }
    public void setDateModification(LocalDateTime dateModification) { this.dateModification = dateModification; }

    @Override
    public boolean equals(@Nullable Object o) {
        if (this == o) return true;
        if (!(o instanceof HistoriqueModification other)) return false;
        return Objects.equals(id, other.id);
    }

    @Override
    public int hashCode() { return Objects.hashCode(id); }
}
