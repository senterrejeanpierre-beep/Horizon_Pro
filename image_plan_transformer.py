from pathlib import Path

import cv2
import numpy as np


def transformer_image_en_plan(input_path: str, output_path: str) -> None:
    """Transforme une photo en image type plan: fond blanc, contours noirs."""
    # Parametres ajustables selon la qualite des photos chantier.
    blur_kernel_size = (5, 5)
    canny_threshold_low = 50
    canny_threshold_high = 150
    trait_epaisseur = 1
    taille_bruit_min = 25

    image = cv2.imread(input_path)
    if image is None:
        raise FileNotFoundError(f"Image introuvable ou illisible: {input_path}")

    gris = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    flou = cv2.GaussianBlur(gris, blur_kernel_size, 0)

    contours = cv2.Canny(flou, canny_threshold_low, canny_threshold_high)

    if trait_epaisseur > 1:
        noyau = np.ones((trait_epaisseur, trait_epaisseur), np.uint8)
        contours = cv2.dilate(contours, noyau, iterations=1)

    contours = _supprimer_petits_bruits(contours, taille_bruit_min)

    plan = cv2.bitwise_not(contours)

    chemin_sortie = Path(output_path)
    if chemin_sortie.suffix.lower() != ".png":
        chemin_sortie = chemin_sortie.with_suffix(".png")

    chemin_sortie.parent.mkdir(parents=True, exist_ok=True)
    if not cv2.imwrite(str(chemin_sortie), plan):
        raise OSError(f"Impossible d'ecrire l'image: {chemin_sortie}")


def _supprimer_petits_bruits(image_contours: np.ndarray, taille_min: int) -> np.ndarray:
    """Supprime les petits composants isoles dans une image de contours."""
    nombre_labels, labels, stats, _ = cv2.connectedComponentsWithStats(
        image_contours, connectivity=8
    )

    nettoyee = np.zeros_like(image_contours)
    for label in range(1, nombre_labels):
        aire = stats[label, cv2.CC_STAT_AREA]
        if aire >= taille_min:
            nettoyee[labels == label] = 255

    return nettoyee
