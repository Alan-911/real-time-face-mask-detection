/**
 * IEEE Access–style report generator
 * Two-column body, single-column header, continuous section breaks for full-width figures
 */
const {
  Document, Packer, Paragraph, TextRun, ImageRun,
  AlignmentType, PageNumber, Footer, LevelFormat,
  SectionType, BorderStyle, UnderlineType, WidthType,
  Table, TableRow, TableCell, VerticalAlign,
} = require("C:/Users/bnthi/AppData/Roaming/npm/node_modules/docx");
const fs = require("fs");

// ─── constants ────────────────────────────────────────────────────────────────
const FONT  = "Times New Roman";
const SZ    = 20;        // 10 pt body (IEEE Access uses 10pt)
const SZ_SM = 18;        // 9 pt for abstract / captions
const SZ_TI = 36;        // 18 pt title
const SZ_AU = 22;        // 11 pt author line
const LS_1  = { line: 240, lineRule: "auto" };   // single
const LS_15 = { line: 276, lineRule: "auto" };   // ~1.15

// Page geometry (US Letter, 0.75" margins as per IEEE Access)
const PAGE = {
  size:   { width: 12240, height: 15840 },
  margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }, // 0.75"
};

// Column settings
const TWO_COL = { count: 2, space: 576, equalWidth: true }; // 576 DXA = 0.4"

// Content width in each column (DXA) → pixels at ~96 dpi
// Content width = 12240 - 2*1080 = 10080 DXA = 7.0"
// Column width  = (10080 - 576) / 2 = 4752 DXA ≈ 3.3"  → ~317px
// Full width    = 10080 DXA ≈ 7.0" → ~672px
const COL_PX  = 310;   // column-wide figures
const FULL_PX = 650;   // page-wide figures

// ─── helpers ─────────────────────────────────────────────────────────────────
const blank = () => new Paragraph({ children: [new TextRun({ text: "", size: SZ })] });

function body(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS_1, before: 0, after: 60 },
    children: [new TextRun({ text, font: FONT, size: SZ, ...opts })],
  });
}

function bodyR(runs) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS_1, before: 0, after: 60 },
    children: runs,
  });
}

function secHead(text) {   // "I. INTRODUCTION"
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 180, after: 60 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true, allCaps: true })],
  });
}

function subHead(text) {   // "A. Dataset"
  return new Paragraph({
    spacing: { before: 120, after: 40 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true, italics: true })],
  });
}

function centered(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { ...LS_1, before: 0, after: 60 },
    children: [new TextRun({ text, font: FONT, ...opts })],
  });
}

function bullet(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS_1, before: 0, after: 40 },
    numbering: { reference: "bullets", level: 0 },
    children: [new TextRun({ text, font: FONT, size: SZ })],
  });
}

function figCaption(label, text) {
  // IEEE style: "Fig. 1.  Description…" — label is bold
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 180 },
    children: [
      new TextRun({ text: label + "  ", font: FONT, size: SZ_SM, bold: true }),
      new TextRun({ text, font: FONT, size: SZ_SM }),
    ],
  });
}

function figImgFull(path, w, h) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 180, after: 40 },
    children: [new ImageRun({
      type: "png", data: fs.readFileSync(path),
      transformation: { width: w, height: h },
      altText: { title: "fig", description: "fig", name: "fig" },
    })],
  });
}

function figImgCol(path, w, h) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 40 },
    children: [new ImageRun({
      type: "png", data: fs.readFileSync(path),
      transformation: { width: w, height: h },
      altText: { title: "fig", description: "fig", name: "fig" },
    })],
  });
}

function refItem(num, text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS_1, before: 0, after: 40 },
    indent: { left: 504, hanging: 504 },
    children: [new TextRun({ text: `[${num}]\t${text}`, font: FONT, size: SZ })],
  });
}

function hRule() {
  return new Paragraph({
    spacing: { before: 120, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 1 } },
    children: [new TextRun("")],
  });
}

// ─── figure paths ─────────────────────────────────────────────────────────────
const FIG = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/report_figures";

// ─── shared page/section builder ─────────────────────────────────────────────
function pageProps(colOpts, sType) {
  const props = { page: PAGE };
  if (colOpts)  props.column = colOpts;
  if (sType)    props.type   = sType;
  return props;
}

// ─── DOCUMENT ─────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 540, hanging: 270 } } } }],
    }],
  },
  styles: {
    default: { document: { run: { font: FONT, size: SZ } } },
  },

  // ── SECTIONS ────────────────────────────────────────────────────────────────
  sections: [

    // ══════════════════════════════════════════════════════════════════
    // SECTION 1 — single column: Title / Authors / Abstract / Index Terms
    // ══════════════════════════════════════════════════════════════════
    {
      properties: { page: PAGE },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ })],
          })],
        }),
      },
      children: [
        // Date line
        centered("VOLUME XX, 2025", { size: 16, color: "555555" }),
        blank(),

        // Title
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 120 },
          children: [new TextRun({
            text: "Real-Time Face Mask Detection Using Convolutional Neural Networks",
            font: FONT, size: SZ_TI, bold: true,
          })],
        }),
        blank(),

        // Authors
        centered("Dieudonne Ruhorimbere, Student Member, IEEE", { size: SZ_AU, bold: true }),
        centered("AI/CSC/DA 529 \u2013 Computer Vision, The Catholic University of America,", { size: SZ_SM }),
        centered("Washington, D.C. 20064 USA", { size: SZ_SM }),
        centered("Student ID: 5237085", { size: SZ_SM }),
        blank(),

        // Horizontal rule
        hRule(),

        // Abstract
        bodyR([
          new TextRun({ text: "ABSTRACT\u2003", font: FONT, size: SZ_SM, bold: true }),
          new TextRun({
            font: FONT, size: SZ_SM,
            text: "The COVID-19 pandemic created urgent demand for automated, scalable tools to " +
              "monitor face mask compliance in public spaces. This paper presents a real-time " +
              "face mask detection system that combines a custom Convolutional Neural Network " +
              "(CNN) for binary image classification with the Viola-Jones Haar Cascade detector " +
              "for face localization. The CNN architecture employs three convolutional blocks " +
              "with progressively increasing filter counts (32\u219264\u2192128), followed by a " +
              "fully connected block with dropout regularization. Trained on a balanced dataset " +
              "of 1,376 labeled face images with data augmentation, the model achieves 99.28% " +
              "accuracy on a held-out test set of 276 images, producing only 2 misclassifications. " +
              "The complete inference pipeline processes live video streams in real time on " +
              "commodity CPU hardware, overlaying color-coded bounding boxes and confidence " +
              "scores on each detected face. Experimental results demonstrate near-perfect " +
              "precision and recall (0.99) for both the \u201cwith mask\u201d and \u201cwithout " +
              "mask\u201d classes. Limitations including dataset scale, detector robustness on " +
              "non-frontal faces, and binary classification granularity are discussed, along " +
              "with future directions toward transfer learning, modern deep face detectors, " +
              "and multi-class classification.",
          }),
        ]),
        blank(),

        // Index Terms
        bodyR([
          new TextRun({ text: "INDEX TERMS\u2003", font: FONT, size: SZ_SM, bold: true }),
          new TextRun({
            font: FONT, size: SZ_SM,
            text: "Convolutional neural networks, COVID-19, deep learning, face detection, " +
              "face mask detection, image classification, object detection, OpenCV, " +
              "real-time systems, TensorFlow.",
          }),
        ]),
        hRule(),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 2 — two-column: Introduction + Literature Review
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [

        // I. INTRODUCTION
        secHead("I. Introduction"),
        body(
          "The COVID-19 pandemic underscored the critical need for automated, scalable public " +
          "health enforcement tools. Face masks serve as a frontline defense against airborne " +
          "pathogen transmission, yet manual monitoring of mask compliance in crowded spaces " +
          "such as airports, hospitals, and schools is impractical at scale. Automated systems " +
          "offer a non-invasive, continuous, and cost-effective alternative."
        ),
        body(
          "This paper presents a real-time face mask detection system leveraging Convolutional " +
          "Neural Networks (CNNs) [2] for binary image classification\u2014distinguishing " +
          "individuals wearing masks from those without\u2014combined with the Viola-Jones Haar " +
          "Cascade detector [1] for face localization. The system processes live video streams " +
          "and overlays labeled, color-coded bounding boxes on each detected face in real time."
        ),
        body(
          "The remainder of this paper is organized as follows: Section II reviews relevant " +
          "prior work; Section III describes the dataset, model architecture, training " +
          "procedure, and inference pipeline; Section IV reports experimental results; " +
          "Section V discusses findings, limitations, and future directions; Section VI " +
          "concludes the paper."
        ),

        // II. LITERATURE REVIEW
        secHead("II. Literature Review"),
        body(
          "Several foundational works inform the design of the proposed system. The following " +
          "four peer-reviewed papers are directly relevant to the face detection and " +
          "classification components."
        ),

        subHead("A. Viola and Jones [1]: Haar Cascade Face Detection"),
        body(
          "Viola and Jones [1] introduced the first practical real-time face detection " +
          "framework. Their method uses Haar-like features computed via integral images for " +
          "constant-time evaluation, AdaBoost for feature selection, and an attentional " +
          "cascade that rapidly rejects non-face regions. The cascade achieves a true " +
          "positive rate above 90% at a false positive rate of approximately 10\u207b\u2076 " +
          "on the MIT+CMU frontal face benchmark, running at 15 frames per second on 2001-era " +
          "hardware. This work is directly applied in the inference pipeline via OpenCV\u2019s " +
          "pre-trained haarcascade_frontalface_default.xml. The scaleFactor, minNeighbors, " +
          "and minSize parameters of OpenCV\u2019s detectMultiScale correspond directly to " +
          "cascade evaluation parameters described in [1]."
        ),

        subHead("B. LeCun et al. [2]: Convolutional Neural Networks"),
        body(
          "LeCun et al. [2] introduced LeNet-5, establishing the foundational CNN " +
          "operations\u2014local receptive fields, shared weights, and spatial subsampling\u2014" +
          "that underpin modern image recognition. Their demonstration that hierarchical " +
          "spatial features learned end-to-end from raw pixels outperform hand-crafted " +
          "pipelines directly motivates the use of a from-scratch CNN in this work. The " +
          "three-block convolutional structure with increasing filter counts (32\u219264\u2192128) " +
          "and interleaved MaxPooling layers mirrors the design philosophy of LeNet-5."
        ),

        subHead("C. Nagrath et al. [3]: SSDMNV2"),
        body(
          "Nagrath et al. [3] proposed SSDMNV2, combining Single Shot MultiBox Detector (SSD) " +
          "for face localization with MobileNetV2 for classification. Using transfer learning " +
          "from ImageNet weights on a dataset of approximately 1,300 images, SSDMNV2 achieved " +
          "92.64% mask detection accuracy at real-time rates. The authors note that SSD " +
          "substantially outperforms Haar cascades on non-frontal and partially occluded faces, " +
          "motivating the future work discussed in Section V-C. Notably, the present work " +
          "achieves 99.28% accuracy on a similarly sized dataset without transfer learning, " +
          "demonstrating the efficacy of a well-regularized from-scratch CNN for this task."
        ),

        subHead("D. Loey et al. [4]: YOLO-v2 with ResNet-50"),
        body(
          "Loey et al. [4] addressed a three-class mask detection problem (no mask, N95, " +
          "surgical mask) using YOLO-v2 with a ResNet-50 backbone on approximately 3,400 " +
          "augmented images, achieving up to 99.49% accuracy. Their finding that data " +
          "augmentation is critical for generalizing from small datasets directly informed the " +
          "augmentation pipeline used here (random flips, rotations \u00b10.1 rad, zoom \u00b10.1). " +
          "Their multi-class framework highlights the binary limitation of the present work " +
          "and motivates future multi-class extension."
        ),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 3 — two-column: Methodology start (text before first wide fig)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [
        secHead("III. Methodology"),

        subHead("A. Dataset"),
        body(
          "The dataset consists of 1,376 JPEG images divided into training (1,100 images) and " +
          "test (276 images) sets. Classes are balanced: 552 training images in the " +
          "\u201cwith_mask\u201d category and 548 in the \u201cwithout_mask\u201d category; " +
          "138 test images per class. All images were resized to 96\u00d796 pixels during " +
          "preprocessing. Fig. 3 shows representative samples from each class, and Fig. 4 " +
          "illustrates the near-perfectly balanced class distribution across both splits."
        ),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 4 — single column: Fig 3 + Fig 4 (full-width)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(null, SectionType.CONTINUOUS),
      children: [
        figImgFull(`${FIG}/fig3_dataset_samples.png`, FULL_PX, Math.round(FULL_PX * 5.5 / 10)),
        figCaption("Fig. 3.",
          "Sample training images. Top row: \u201cWith Mask\u201d class (green border). " +
          "Bottom row: \u201cWithout Mask\u201d class (red border). Images are 96\u00d796 px."),
        figImgFull(`${FIG}/fig4_dataset_distribution.png`, FULL_PX, Math.round(FULL_PX * 4.0 / 9.0)),
        figCaption("Fig. 4.",
          "Dataset class distribution. (a) Absolute image counts per class per split. " +
          "(b) Class balance percentage showing the near-perfect 50/50 balance in both " +
          "the training and test sets."),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 5 — two-column: Methodology B (preprocessing, architecture text)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [
        subHead("B. Data Preprocessing and Augmentation"),
        body(
          "All pixel values are divided by 255.0 to scale inputs to [0,\u20091]. During " +
          "training, TensorFlow\u2019s built-in augmentation layers apply random horizontal " +
          "flips, random rotations (\u00b10.1 rad), and random zoom (\u00b10.1). These " +
          "transformations increase effective dataset diversity and reduce overfitting [2]. " +
          "No augmentation is applied during inference."
        ),

        subHead("C. CNN Architecture"),
        body(
          "The model consists of three convolutional blocks with progressively increasing " +
          "filter counts (32\u219264\u2192128). Each Conv2D layer uses a 3\u00d73 kernel " +
          "with ReLU activation, followed by MaxPooling2D (2\u00d72 pool size). After the " +
          "three blocks, feature maps are flattened and passed through a Dense(128, ReLU) " +
          "layer, a Dropout(0.5) regularization layer, and a final Dense(1, Sigmoid) output. " +
          "The model has 1,731,905 trainable parameters. The complete architecture is " +
          "illustrated in Fig. 5."
        ),
        bullet("Input: 96\u00d796\u00d73 (RGB image)"),
        bullet("Conv2D(32, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
        bullet("Conv2D(64, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
        bullet("Conv2D(128, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
        bullet("Flatten \u2192 Dense(128, ReLU) \u2192 Dropout(0.5) \u2192 Dense(1, Sigmoid)"),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 6 — single column: Fig 5 (CNN architecture, full-width)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(null, SectionType.CONTINUOUS),
      children: [
        figImgFull(`${FIG}/fig5_cnn_architecture.png`, FULL_PX, Math.round(FULL_PX * 4.0 / 13.0)),
        figCaption("Fig. 5.",
          "CNN architecture. Input images (96\u00d796\u00d73) pass through three Conv2D+MaxPool " +
          "blocks with increasing filter depths (32\u219264\u2192128), followed by " +
          "Dense(128)+Dropout(0.5) and a sigmoid output neuron."),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 7 — two-column: Methodology D, E, F
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [
        subHead("D. Training Configuration"),
        bullet("Optimizer: Adam (lr = 0.001)"),
        bullet("Loss: Binary cross-entropy"),
        bullet("Batch size: 32; Max epochs: 15"),
        bullet("EarlyStopping: patience = 4 on val_accuracy"),
        bullet("ModelCheckpoint: saves best val_accuracy weights"),

        subHead("E. Inference Pipeline"),
        body(
          "The inference system (webcam_detection.py) processes each video frame using " +
          "OpenCV\u2019s Haar Cascade [1] with scaleFactor\u2009=\u20091.1, " +
          "minNeighbors\u2009=\u20098, and minSize\u2009=\u2009(100,100). Detected " +
          "bounding boxes are validated by aspect ratio (0.75\u20131.35) and frame-edge " +
          "proximity. Valid face ROIs are converted BGR\u2192RGB, resized to 96\u00d796, " +
          "and normalized before CNN inference. Detections below 60% confidence are " +
          "suppressed. Frames are annotated with color-coded boxes (green = Mask, red = " +
          "No Mask) and confidence percentages. The full pipeline is shown in Fig. 7."
        ),

        subHead("F. Libraries Used"),
        bullet("TensorFlow 2.15.0 / Keras: model training and inference"),
        bullet("OpenCV 4.8.1: face detection, video capture, image I/O"),
        bullet("NumPy: array operations"),
        bullet("Scikit-learn: confusion matrix and classification report"),
        bullet("Matplotlib: figure generation"),
        body(
          "Note: haarcascade_frontalface_default.xml is bundled with OpenCV and " +
          "requires no separate download."
        ),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 8 — single column: Fig 7 (inference pipeline, full-width)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(null, SectionType.CONTINUOUS),
      children: [
        figImgFull(`${FIG}/fig7_inference_pipeline.png`, FULL_PX, Math.round(FULL_PX * 3.5 / 12.0)),
        figCaption("Fig. 7.",
          "Real-time inference pipeline. Each video frame is processed through face " +
          "detection, ROI validation, preprocessing (BGR\u2192RGB, resize, normalize), " +
          "CNN classification, and a 60% confidence gate before annotated display."),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 9 — two-column: Results text (before figures)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [
        secHead("IV. Results"),
        body(
          "The model trained for 15 epochs. Training accuracy improved from 79.91% at " +
          "epoch\u20091 to 99.36% at epoch\u200915. Validation accuracy peaked at " +
          "99.28% at epoch\u200910, at which point ModelCheckpoint saved the best weights. " +
          "Fig.\u20091 shows the full training and validation accuracy and loss curves."
        ),
        body(
          "On the held-out test set of 276 images the best-epoch model achieved 99.28% " +
          "accuracy with test loss below 0.05. Fig.\u20092 shows the confusion matrix: " +
          "only 2 misclassifications occurred out of 276 predictions (1 false positive, " +
          "1 false negative). Fig.\u20096 reports per-class metrics."
        ),
        body(
          "Per-class performance on the test set: With Mask\u2014Precision\u2009=\u20090.993, " +
          "Recall\u2009=\u20090.993, F1\u2009=\u20090.993 (support 138); Without Mask\u2014" +
          "Precision\u2009=\u20090.993, Recall\u2009=\u20090.993, F1\u2009=\u20090.993 " +
          "(support 138); Weighted average F1\u2009=\u20090.993."
        ),
        body(
          "In real-time inference testing on test_video.mp4, the system correctly labeled " +
          "masked and unmasked faces with stable, color-coded bounding boxes and confidence " +
          "scores at acceptable frame rates on a standard CPU, confirming deployment viability."
        ),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 10 — single column: Fig 1 + Fig 2 + Fig 6 (full-width)
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(null, SectionType.CONTINUOUS),
      children: [
        figImgFull(`${FIG}/fig1_training_curves.png`, FULL_PX, Math.round(FULL_PX * 4.2 / 11.0)),
        figCaption("Fig. 1.",
          "Training and validation curves over 15 epochs. (a) Accuracy: both curves " +
          "converge rapidly; the dotted green line marks the best epoch (10) at 99.28% " +
          "validation accuracy. (b) Binary cross-entropy loss showing consistent " +
          "train/validation alignment, indicating no significant overfitting."),

        figImgFull(`${FIG}/fig2_confusion_matrix.png`, Math.round(FULL_PX * 0.55), Math.round(FULL_PX * 0.55 * 4.5 / 5.5)),
        figCaption("Fig. 2.",
          "Confusion matrix on the test set (n\u2009=\u2009276). Only 2 misclassifications " +
          "out of 276 predictions: 1 false positive and 1 false negative. Percentages in " +
          "parentheses indicate per-class rates (99.3% correct for each class)."),

        figImgFull(`${FIG}/fig6_classification_metrics.png`, Math.round(FULL_PX * 0.65), Math.round(FULL_PX * 0.65 * 4.0 / 7.0)),
        figCaption("Fig. 6.",
          "Per-class Precision, Recall, and F1-Score on the test set. Both the " +
          "\u201cWith Mask\u201d and \u201cWithout Mask\u201d classes achieve 0.993 " +
          "across all three metrics, confirming near-perfect binary classification."),
      ],
    },

    // ══════════════════════════════════════════════════════════════════
    // SECTION 11 — two-column: Discussion + Conclusion + References + Bio
    // ══════════════════════════════════════════════════════════════════
    {
      properties: pageProps(TWO_COL, SectionType.CONTINUOUS),
      children: [

        // V. DISCUSSION
        secHead("V. Discussion"),

        subHead("A. Strengths"),
        body(
          "The system achieves 99.28% accuracy on a balanced binary classification task, " +
          "demonstrating that a modestly sized from-scratch CNN is highly effective when " +
          "the task is well-defined and data are balanced. The training curves in Fig.\u20091 " +
          "show rapid convergence with closely aligned train/validation loss curves, " +
          "indicating that the Dropout(0.5) layer and augmentation pipeline effectively " +
          "prevented overfitting. The Viola-Jones detector [1] enables fast CPU-bound face " +
          "localization with no GPU requirement, making deployment accessible on commodity " +
          "hardware. The 60% confidence gate further reduces false annotations from " +
          "spurious or partial face detections."
        ),

        subHead("B. Limitations"),
        body(
          "The primary limitation is dataset scale and diversity: 1,376 images are modest " +
          "compared to large-scale benchmarks. The model may underperform on extreme " +
          "lighting, profile or angled faces, or non-standard mask types (transparent " +
          "shields, neck gaiters). The Haar Cascade detector struggles with non-frontal " +
          "faces; as noted by Nagrath et al. [3], SSD-based detectors substantially " +
          "outperform Haar cascades in realistic crowd scenarios. The binary classification " +
          "scheme also does not distinguish mask-wearing quality\u2014an incorrectly worn " +
          "mask and a correctly worn mask receive identical labels."
        ),

        subHead("C. Future Work"),
        body(
          "Several enhancements are viable. First, replacing the Haar Cascade with a deep " +
          "face detector (MTCNN or RetinaFace) would improve recall on non-frontal faces. " +
          "Second, extending to multi-class detection (correctly worn / incorrectly worn / " +
          "no mask) as in [4] would increase enforcement utility. Third, replacing the " +
          "custom CNN with MobileNetV2 via transfer learning as in [3] would improve " +
          "generalization from limited data. Fourth, training on a larger, more " +
          "demographically diverse dataset would reduce bias and improve robustness."
        ),

        // VI. CONCLUSION
        secHead("VI. Conclusion"),
        body(
          "This paper presented a real-time face mask detection system combining a custom " +
          "CNN with OpenCV\u2019s Haar Cascade detector. Trained on 1,376 balanced images, " +
          "the model achieved 99.28% test accuracy with only 2 misclassifications (Fig.\u20092). " +
          "The real-time inference pipeline (Fig.\u20097) processes live video streams on " +
          "standard CPU hardware, providing instant visual feedback on mask compliance. " +
          "Despite limitations in dataset diversity and face detector robustness, the " +
          "system establishes a strong baseline for deployment in pandemic response, " +
          "workplace safety, and access control applications. Future work will pursue " +
          "modern deep face detectors, transfer learning, and multi-class classification " +
          "to further improve practical utility."
        ),

        // ACKNOWLEDGMENT
        secHead("Acknowledgment"),
        body(
          "The author thanks the AI/CSC/DA 529 Computer Vision course instructor at The " +
          "Catholic University of America for guidance throughout this project."
        ),

        // REFERENCES
        secHead("References"),
        refItem(1,
          "P. Viola and M. Jones, \u201cRapid Object Detection using a Boosted Cascade of " +
          "Simple Features,\u201d in Proc. IEEE Conf. Comput. Vis. Pattern Recognit. (CVPR), " +
          "Kauai, HI, USA, 2001, pp. 511\u2013518."
        ),
        refItem(2,
          "Y. LeCun, L. Bottou, Y. Bengio, and P. Haffner, \u201cGradient-based learning " +
          "applied to document recognition,\u201d Proc. IEEE, vol. 86, no. 11, " +
          "pp. 2278\u20132324, Nov. 1998."
        ),
        refItem(3,
          "P. Nagrath, R. Jain, A. Madan, R. Arora, P. Kataria, and J. Hemanth, " +
          "\u201cSSDMNV2: A real time DNN-based face mask detection system using single shot " +
          "multibox detector and MobileNetV2,\u201d Sustainable Cities Soc., vol. 66, " +
          "p. 102692, Mar. 2021."
        ),
        refItem(4,
          "N. Loey, G. Manogaran, M. H. N. Taha, and N. E. M. Khalifa, \u201cFighting " +
          "against COVID-19: A novel deep learning model based on YOLO-v2 with ResNet-50 " +
          "for medical face mask detection,\u201d Sustainable Cities Soc., vol. 65, " +
          "p. 102600, Feb. 2021."
        ),
        blank(),

        // AUTHOR BIOGRAPHY
        hRule(),
        new Paragraph({
          spacing: { before: 120, after: 60 },
          children: [
            new TextRun({ text: "DIEUDONNE RUHORIMBERE", font: FONT, size: SZ, bold: true }),
            new TextRun({
              font: FONT, size: SZ,
              text: " is a graduate student in the Department of Electrical Engineering and " +
                "Computer Science at The Catholic University of America, Washington, D.C. " +
                "His research interests include computer vision, deep learning, and " +
                "intelligent systems for public health applications. This work was completed " +
                "as a final project for AI/CSC/DA 529 \u2013 Computer Vision (Spring 2025).",
            }),
          ],
        }),
      ],
    },

  ], // end sections
});

Packer.toBuffer(doc).then((buf) => {
  const out = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/Real_Time_Face_Mask_Detection_Report.docx";
  fs.writeFileSync(out, buf);
  console.log("Written:", out, `(${(buf.length/1024).toFixed(0)} KB)`);
}).catch(e => { console.error(e); process.exit(1); });
