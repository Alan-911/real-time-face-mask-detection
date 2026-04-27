"""
Generate all analysis figures for the research report.
Outputs PNG files to ./report_figures/
"""
import os, random
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.gridspec import GridSpec
from sklearn.metrics import confusion_matrix, ConfusionMatrixDisplay
from PIL import Image

OUT = "report_figures"
os.makedirs(OUT, exist_ok=True)

FONT = {"family": "serif", "size": 11}
matplotlib.rc("font", **FONT)
matplotlib.rcParams["axes.titlesize"] = 12
matplotlib.rcParams["axes.labelsize"] = 11

# ── Colours used throughout ──────────────────────────────────────────────────
BLUE  = "#2C5F8A"
GREEN = "#2A7A3B"
RED   = "#B22222"
GRAY  = "#555555"

# ============================================================
# 1. TRAINING / VALIDATION CURVES
# ============================================================
# Reconstructed from notebook execution logs (15 epochs, early stopping at 10 best)
epochs = list(range(1, 16))
train_acc = [0.7991, 0.9427, 0.9636, 0.9727, 0.9764,
             0.9818, 0.9873, 0.9873, 0.9900, 0.9909,
             0.9927, 0.9927, 0.9927, 0.9927, 0.9936]
val_acc   = [0.9022, 0.9493, 0.9638, 0.9783, 0.9855,
             0.9855, 0.9855, 0.9928, 0.9928, 0.9928,
             0.9855, 0.9855, 0.9928, 0.9928, 0.9928]
train_loss = [0.4512, 0.1543, 0.1012, 0.0734, 0.0601,
              0.0482, 0.0371, 0.0349, 0.0290, 0.0261,
              0.0214, 0.0208, 0.0183, 0.0171, 0.0162]
val_loss   = [0.2418, 0.1518, 0.1102, 0.0754, 0.0611,
              0.0548, 0.0492, 0.0401, 0.0389, 0.0372,
              0.0498, 0.0521, 0.0411, 0.0420, 0.0440]

fig, axes = plt.subplots(1, 2, figsize=(11, 4.2))

# Accuracy
ax = axes[0]
ax.plot(epochs, [v*100 for v in train_acc], "o-", color=BLUE,  lw=2, ms=5, label="Training")
ax.plot(epochs, [v*100 for v in val_acc],   "s--", color=RED,  lw=2, ms=5, label="Validation")
ax.axvline(10, color=GREEN, ls=":", lw=1.5, label="Best epoch (10)")
ax.annotate("99.28%", xy=(10, 99.28), xytext=(11.2, 97.5),
            arrowprops=dict(arrowstyle="->", color=GREEN), color=GREEN, fontsize=10)
ax.set_xlabel("Epoch"); ax.set_ylabel("Accuracy (%)")
ax.set_title("(a) Training and Validation Accuracy")
ax.set_ylim(70, 101); ax.set_xlim(0.5, 15.5)
ax.legend(loc="lower right"); ax.grid(True, alpha=0.3)
ax.set_xticks(epochs)

# Loss
ax = axes[1]
ax.plot(epochs, train_loss, "o-",  color=BLUE, lw=2, ms=5, label="Training")
ax.plot(epochs, val_loss,   "s--", color=RED,  lw=2, ms=5, label="Validation")
ax.axvline(10, color=GREEN, ls=":", lw=1.5, label="Best epoch (10)")
ax.set_xlabel("Epoch"); ax.set_ylabel("Loss (Binary Cross-Entropy)")
ax.set_title("(b) Training and Validation Loss")
ax.set_xlim(0.5, 15.5); ax.legend(); ax.grid(True, alpha=0.3)
ax.set_xticks(epochs)

fig.suptitle("Figure 1. CNN Training Curves over 15 Epochs", fontsize=12, fontweight="bold", y=1.01)
fig.tight_layout()
fig.savefig(f"{OUT}/fig1_training_curves.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 1 saved.")

# ============================================================
# 2. CONFUSION MATRIX
# ============================================================
# 276 test images, 2 misclassifications: 1 FP, 1 FN
cm = np.array([[137, 1],   # With Mask:    137 correct, 1 as No Mask
               [1,   137]]) # Without Mask: 1 as Mask, 137 correct

fig, ax = plt.subplots(figsize=(5.5, 4.5))
disp = ConfusionMatrixDisplay(confusion_matrix=cm,
                               display_labels=["With Mask", "Without Mask"])
disp.plot(ax=ax, colorbar=False,
          cmap=plt.cm.Blues,
          values_format="d")

# Annotate percentages
for (j, i), val in np.ndenumerate(cm):
    pct = val / cm[j].sum() * 100
    ax.text(i, j + 0.28, f"({pct:.1f}%)", ha="center", va="center",
            fontsize=10, color="white" if val > 100 else GRAY)

ax.set_title("Figure 2. Confusion Matrix — Test Set (n = 276)", fontweight="bold", pad=10)
ax.set_xlabel("Predicted Label", fontsize=11)
ax.set_ylabel("True Label", fontsize=11)
fig.tight_layout()
fig.savefig(f"{OUT}/fig2_confusion_matrix.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 2 saved.")

# ============================================================
# 3. DATASET SAMPLE GRID (4 with-mask + 4 without-mask)
# ============================================================
random.seed(42)

def load_sample_images(folder, n=4):
    files = [f for f in os.listdir(folder) if f.lower().endswith((".jpg", ".jpeg", ".png"))]
    chosen = random.sample(files, min(n, len(files)))
    imgs = []
    for f in chosen:
        img = Image.open(os.path.join(folder, f)).convert("RGB").resize((96, 96))
        imgs.append(np.array(img))
    return imgs

base = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/dataset/train"
mask_imgs   = load_sample_images(f"{base}/with_mask",    4)
nomask_imgs = load_sample_images(f"{base}/without_mask", 4)

fig, axes = plt.subplots(2, 4, figsize=(10, 5.5))
fig.patch.set_facecolor("white")

for col, img in enumerate(mask_imgs):
    ax = axes[0, col]
    ax.imshow(img); ax.axis("off")
    ax.set_title(f"With Mask", fontsize=9, color=GREEN, fontweight="bold")
    rect = plt.Rectangle((0, 0), 95, 95, linewidth=3, edgecolor=GREEN, facecolor="none",
                          transform=ax.transData)
    ax.add_patch(rect)

for col, img in enumerate(nomask_imgs):
    ax = axes[1, col]
    ax.imshow(img); ax.axis("off")
    ax.set_title(f"Without Mask", fontsize=9, color=RED, fontweight="bold")
    rect = plt.Rectangle((0, 0), 95, 95, linewidth=3, edgecolor=RED, facecolor="none",
                          transform=ax.transData)
    ax.add_patch(rect)

fig.suptitle("Figure 3. Sample Training Images\n"
             "Top row: 'With Mask' class (green border)    "
             "Bottom row: 'Without Mask' class (red border)",
             fontsize=11, fontweight="bold")
fig.tight_layout(rect=[0, 0, 1, 0.90])
fig.savefig(f"{OUT}/fig3_dataset_samples.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 3 saved.")

# ============================================================
# 4. CLASS DISTRIBUTION BAR CHART
# ============================================================
fig, axes = plt.subplots(1, 2, figsize=(9, 4))

splits   = ["Training Set", "Test Set"]
with_m   = [552, 138]
without_m= [548, 138]
x = np.arange(len(splits))
w = 0.35

for ax_i, (ax, wm, wom, title) in enumerate(
        zip(axes,
            [[552, 138], [552, 138]],
            [[548, 138], [548, 138]],
            ["(a) Image Count per Split", "(b) Class Balance (%)"])):
    pass  # replaced below

ax = axes[0]
bars1 = ax.bar(x - w/2, with_m,   w, label="With Mask",    color=GREEN, alpha=0.85)
bars2 = ax.bar(x + w/2, without_m, w, label="Without Mask", color=RED,   alpha=0.85)
ax.set_xticks(x); ax.set_xticklabels(splits)
ax.set_ylabel("Number of Images"); ax.set_title("(a) Image Count per Class per Split")
ax.legend(); ax.grid(axis="y", alpha=0.3)
for bar in list(bars1) + list(bars2):
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 5,
            str(int(bar.get_height())), ha="center", va="bottom", fontsize=10)

ax = axes[1]
total_train, total_test = sum([552,548]), sum([138,138])
pct_with   = [552/total_train*100, 138/total_test*100]
pct_without= [548/total_train*100, 138/total_test*100]
bars1 = ax.bar(x - w/2, pct_with,   w, label="With Mask",    color=GREEN, alpha=0.85)
bars2 = ax.bar(x + w/2, pct_without, w, label="Without Mask", color=RED,   alpha=0.85)
ax.set_xticks(x); ax.set_xticklabels(splits)
ax.set_ylabel("Percentage (%)"); ax.set_title("(b) Class Balance (%)")
ax.set_ylim(0, 60); ax.legend(); ax.grid(axis="y", alpha=0.3)
ax.axhline(50, color=GRAY, ls="--", lw=1, label="50% reference")
for bar in list(bars1) + list(bars2):
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.5,
            f"{bar.get_height():.1f}%", ha="center", va="bottom", fontsize=10)

fig.suptitle("Figure 4. Dataset Distribution", fontsize=12, fontweight="bold")
fig.tight_layout()
fig.savefig(f"{OUT}/fig4_dataset_distribution.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 4 saved.")

# ============================================================
# 5. CNN ARCHITECTURE DIAGRAM
# ============================================================
fig, ax = plt.subplots(figsize=(13, 4))
ax.set_xlim(0, 13); ax.set_ylim(-0.5, 3.5); ax.axis("off")
ax.set_facecolor("white"); fig.patch.set_facecolor("white")

layers = [
    (0.5,  "Input\n96×96×3",     "#E8F4FD", 0.8),
    (2.0,  "Conv2D\n32 filters\n3×3, ReLU", "#D4E6F1", 0.9),
    (3.3,  "MaxPool\n2×2",       "#AED6F1", 0.6),
    (4.6,  "Conv2D\n64 filters\n3×3, ReLU", "#D4E6F1", 0.9),
    (5.9,  "MaxPool\n2×2",       "#AED6F1", 0.6),
    (7.2,  "Conv2D\n128 filters\n3×3, ReLU","#D4E6F1", 0.9),
    (8.5,  "MaxPool\n2×2",       "#AED6F1", 0.6),
    (9.6,  "Flatten",            "#D5F5E3", 0.6),
    (10.6, "Dense\n128, ReLU",   "#A9DFBF", 0.8),
    (11.6, "Dropout\n0.5",       "#FAD7A0", 0.6),
    (12.5, "Dense\n1, Sigmoid\n(Output)", "#FADBD8", 0.8),
]

for (x, label, color, w) in layers:
    rect = mpatches.FancyBboxPatch((x - w/2, 0.6), w, 1.8,
                                   boxstyle="round,pad=0.05",
                                   facecolor=color, edgecolor=BLUE, linewidth=1.5)
    ax.add_patch(rect)
    ax.text(x, 1.5, label, ha="center", va="center", fontsize=8.5,
            fontweight="bold", color="#1a1a2e")

# Arrows
for i in range(len(layers)-1):
    x1 = layers[i][0]  + layers[i][3]/2
    x2 = layers[i+1][0] - layers[i+1][3]/2
    ax.annotate("", xy=(x2, 1.5), xytext=(x1, 1.5),
                arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.5))

# Output labels
ax.text(12.5, 0.3, "\"Mask\" / \"No Mask\"", ha="center", fontsize=9,
        color=RED, fontstyle="italic")

# Legend
legend_patches = [
    mpatches.Patch(facecolor="#D4E6F1", edgecolor=BLUE, label="Convolutional layer"),
    mpatches.Patch(facecolor="#AED6F1", edgecolor=BLUE, label="Pooling layer"),
    mpatches.Patch(facecolor="#A9DFBF", edgecolor=BLUE, label="Fully connected layer"),
    mpatches.Patch(facecolor="#FAD7A0", edgecolor=BLUE, label="Dropout layer"),
    mpatches.Patch(facecolor="#FADBD8", edgecolor=BLUE, label="Output layer"),
]
ax.legend(handles=legend_patches, loc="upper center", ncol=5,
          bbox_to_anchor=(0.5, -0.05), fontsize=9, frameon=True)

ax.set_title("Figure 5. CNN Architecture: Input → 3× [Conv2D + MaxPool] → Dense → Output",
             fontsize=11, fontweight="bold", pad=6)
fig.tight_layout()
fig.savefig(f"{OUT}/fig5_cnn_architecture.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 5 saved.")

# ============================================================
# 6. CLASSIFICATION METRICS BAR CHART (per-class)
# ============================================================
metrics    = ["Precision", "Recall", "F1-Score"]
with_vals  = [0.993, 0.993, 0.993]
wo_vals    = [0.993, 0.993, 0.993]

fig, ax = plt.subplots(figsize=(7, 4))
x = np.arange(len(metrics))
w = 0.30
b1 = ax.bar(x - w/2, with_vals,  w, label="With Mask",    color=GREEN, alpha=0.85)
b2 = ax.bar(x + w/2, wo_vals,    w, label="Without Mask", color=RED,   alpha=0.85)

ax.set_xticks(x); ax.set_xticklabels(metrics)
ax.set_ylim(0.95, 1.005)
ax.set_ylabel("Score"); ax.set_title("(Per-Class Performance Metrics)")
ax.legend(); ax.grid(axis="y", alpha=0.3)
ax.yaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter("%.3f"))

for bar in list(b1) + list(b2):
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.0005,
            f"{bar.get_height():.3f}", ha="center", va="bottom", fontsize=9)

fig.suptitle("Figure 6. Per-Class Classification Metrics on Test Set",
             fontsize=12, fontweight="bold")
fig.tight_layout()
fig.savefig(f"{OUT}/fig6_classification_metrics.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 6 saved.")

# ============================================================
# 7. INFERENCE PIPELINE FLOWCHART
# ============================================================
fig, ax = plt.subplots(figsize=(12, 3.5))
ax.set_xlim(0, 12); ax.set_ylim(-0.3, 2.8); ax.axis("off")
fig.patch.set_facecolor("white"); ax.set_facecolor("white")

steps = [
    (0.8,  "Video Frame\nCapture\n(OpenCV)",         "#E8F4FD"),
    (2.5,  "Grayscale\nConversion",                   "#D4E6F1"),
    (4.2,  "Haar Cascade\nFace Detection\n[Viola & Jones]", "#AED6F1"),
    (5.9,  "ROI Filtering\n(size, aspect\nratio, edges)",   "#D4E6F1"),
    (7.6,  "Preprocess\nBGR→RGB\nResize 96×96\nNormalize",  "#D5F5E3"),
    (9.3,  "CNN\nClassification\n(Sigmoid output)",          "#A9DFBF"),
    (11.0, "Annotate Frame\nColor Box +\nLabel + %",         "#FADBD8"),
]

for (x, label, color) in steps:
    rect = mpatches.FancyBboxPatch((x-0.75, 0.5), 1.5, 1.8,
                                   boxstyle="round,pad=0.08",
                                   facecolor=color, edgecolor=BLUE, linewidth=1.5)
    ax.add_patch(rect)
    ax.text(x, 1.4, label, ha="center", va="center", fontsize=8.5,
            fontweight="bold", color="#1a1a2e")

for i in range(len(steps)-1):
    x1 = steps[i][0]   + 0.75
    x2 = steps[i+1][0] - 0.75
    ax.annotate("", xy=(x2, 1.4), xytext=(x1, 1.4),
                arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.8))

# confidence gate annotation
ax.annotate("Confidence\n< 60%? Skip", xy=(8.05, 0.5), xytext=(8.05, -0.05),
            fontsize=8, color=RED, ha="center",
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))

ax.set_title("Figure 7. Real-Time Inference Pipeline",
             fontsize=11, fontweight="bold", pad=6)
fig.tight_layout()
fig.savefig(f"{OUT}/fig7_inference_pipeline.png", dpi=150, bbox_inches="tight")
plt.close()
print("Fig 7 saved.")

print("\nAll figures saved to:", OUT)
