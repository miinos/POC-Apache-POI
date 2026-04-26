package com.example.mutuelle_brochure;

import org.springframework.data.jpa.repository.JpaRepository;
import java.util.List;

public interface HistoriqueModificationRepository extends JpaRepository<HistoriqueModification, Long> {
    List<HistoriqueModification> findByClientIdOrderByDateModificationDesc(Long clientId);
}
