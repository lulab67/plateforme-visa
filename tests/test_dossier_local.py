# Stockage provisoire dans un dossier du poste (essais en local avant Bifrost).
import pytest
import stockage


def test_depot_et_lecture_dans_un_dossier_local(tmp_path):
    stockage.utiliser_nas(stockage.DossierLocal(tmp_path, {".pdf"}, 1000), {".pdf"}, 1000)
    try:
        reference = stockage.enregistrer(b"%PDF-1.4 essai", "plan.pdf", ("TEST-01", "documents"))
        assert isinstance(reference, str)
        assert reference.startswith("TEST-01/documents/") and reference.endswith(".pdf")
        assert (tmp_path / reference).read_bytes() == b"%PDF-1.4 essai"
        assert stockage.lire(reference) == b"%PDF-1.4 essai"
        # Type refusé ou chemin qui sort du dossier : refusés.
        with pytest.raises(stockage.ErreurStockage):
            stockage.enregistrer(b"x", "script.exe", ("TEST-01",))
        assert stockage.lire("../secret.txt") is None
    finally:
        stockage.utiliser_memoire()
