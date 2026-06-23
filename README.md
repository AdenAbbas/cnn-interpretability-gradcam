# CNN Interpretability: Grad-CAM, Occlusion Sensitivity & Feature Visualization

Final project for **UFCEKN-30-3 Advanced Machine Learning** (UWE Bristol, 2026), based on Zeiler & Fergus's *"Visualizing and Understanding Convolutional Networks"* (ECCV, 2014).

## Overview

This project re-implements and extends classic CNN interpretability techniques in PyTorch:

- **Feature map visualization** across convolutional layers, tracking how learned representations evolve through training
- **Occlusion sensitivity maps** — measuring how masking regions of an input image affects model confidence
- **Grad-CAM** — gradient-based class activation mapping for visual explanations
- **Occlusion vs. Grad-CAM correlation analysis** — quantitatively comparing the two attribution methods
- **Per-class performance comparison** and **top-5 prediction analysis**

## Repository Contents

| File / Folder | Description |
|---|---|
| `notebook.ipynb` | Main Jupyter notebook — data loading, model definition, training, and all visualizations |
| `report.pdf` | Written report (paper analysis, implementation notes, original contribution) |
| `Features/` | Feature map and filter visualizations |
| `Graphs/` | Occlusion sensitivity, Grad-CAM, correlation, and per-class result plots |

## Key Results

- Compared occlusion sensitivity and Grad-CAM attribution maps on the same inputs to assess agreement between the two interpretability methods
- Visualized feature map evolution across training to show how early layers learn edges/textures while deeper layers learn semantic structure
- Quantified per-class confidence drop under occlusion to identify which classes rely most on localized image regions

## Running the Notebook

The notebook is designed to run on Google Colab with a free T4 GPU — open `notebook.ipynb` and run all cells in order.

## Module

UFCEKN-30-3 Advanced Machine Learning, UWE Bristol 2026 — Vahid Seydi.
