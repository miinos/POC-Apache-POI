package com.example.mutuelle_brochure;

import org.springframework.data.jpa.repository.JpaRepository;
import java.util.Optional;

public interface StatistiquesClientRepository extends JpaRepository<StatistiquesClient, Long> {
    Optional<StatistiquesClient> findByNomIgnoreCaseAndPrenomIgnoreCase(String nom, String prenom);
}
