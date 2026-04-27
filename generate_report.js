const {
  Document, Packer, Paragraph, TextRun, ImageRun, AlignmentType,
  PageNumber, Footer, LevelFormat, BorderStyle
} = require("C:/Users/bnthi/AppData/Roaming/npm/node_modules/docx");
const fs = require("fs");

// ── helpers ──────────────────────────────────────────────────────────────────
const FONT = "Times New Roman";
const SZ   = 24;       // 12 pt (half-points)
const SZ_T = 32;       // 16 pt title
const LS   = { line: 360, lineRule: "auto" }; // 1.5 spacing

function body(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS, before: 0, after: 120 },
    children: [new TextRun({ text, font: FONT, size: SZ })],
  });
}

function bodyMixed(runs) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS, before: 0, after: 120 },
    children: runs,
  });
}

function heading1(text) {
  return new Paragraph({
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true })],
  });
}

function heading2(text) {
  return new Paragraph({
    spacing: { before: 240, after: 80 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true, italics: true })],
  });
}

function centered(text, { bold = false, size = SZ, italic = false } = {}) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 276, before: 0, after: 80 },
    children: [new TextRun({ text, font: FONT, size, bold, italics: italic })],
  });
}

function blank() { return new Paragraph({ children: [new TextRun("")] }); }

function bullet(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS, before: 0, after: 80 },
    numbering: { reference: "bullets", level: 0 },
    children: [new TextRun({ text, font: FONT, size: SZ })],
  });
}

function ref(num, text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LS, before: 0, after: 120 },
    indent: { left: 720, hanging: 720 },
    children: [new TextRun({ text: `[${num}] ${text}`, font: FONT, size: SZ })],
  });
}

function figCaption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 80, after: 240 },
    children: [new TextRun({ text, font: FONT, size: 20, italics: true, color: "444444" })],
  });
}

// Embed a PNG as a centered paragraph
function figImg(imgPath, widthPx, heightPx) {
  const data = fs.readFileSync(imgPath);
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 240, after: 40 },
    children: [new ImageRun({ type: "png", data, transformation: { width: widthPx, height: heightPx },
      altText: { title: "figure", description: "figure", name: "figure" } })],
  });
}

// ── figure paths ─────────────────────────────────────────────────────────────
const FIG = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/report_figures";

// ── document ─────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } } }],
    }],
  },
  styles: {
    default: { document: { run: { font: FONT, size: SZ } } },
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
      },
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ })],
        })],
      }),
    },
    children: [

      // ═══════════════════════════════════════════════════════
      // TITLE PAGE
      // ═══════════════════════════════════════════════════════
      blank(), blank(),
      centered("Real-Time Face Mask Detection Using Convolutional Neural Networks",
               { bold: true, size: SZ_T }),
      blank(),
      centered("Dieudonne Ruhorimbere", { bold: true }),
      centered("Student ID: 5237085"),
      centered("AI/CSC/DA 529 \u2013 Computer Vision"),
      centered("The Catholic University of America"),
      centered("Spring 2025"),
      blank(), blank(),

      // ═══════════════════════════════════════════════════════
      // 1. INTRODUCTION
      // ═══════════════════════════════════════════════════════
      heading1("1. Introduction"),
      body(
        "The COVID-19 pandemic underscored the critical need for automated, scalable public " +
        "health enforcement tools. Face masks serve as a frontline defense against airborne " +
        "pathogen transmission, yet manual monitoring of mask compliance in crowded spaces " +
        "such as airports, hospitals, and schools is impractical at scale. This paper presents " +
        "a real-time face mask detection system that leverages Convolutional Neural Networks " +
        "(CNNs) for binary image classification\u2014distinguishing between individuals wearing " +
        "and not wearing face masks\u2014combined with the Viola-Jones face detection algorithm " +
        "for localization."
      ),
      body(
        "Automated face mask detection has direct real-world impact in pandemic response, " +
        "access control, and workplace safety monitoring. By processing live video streams, " +
        "the proposed system enables instantaneous, non-invasive compliance checks without " +
        "human intervention. The system achieves 99.28% accuracy on a held-out test set of " +
        "276 images, demonstrating its readiness for deployment in controlled environments."
      ),

      // ═══════════════════════════════════════════════════════
      // 2. LITERATURE REVIEW
      // ═══════════════════════════════════════════════════════
      heading1("2. Literature Review"),
      body(
        "A substantial body of research informs both the face detection and classification " +
        "components of this work. The following four peer-reviewed papers are directly " +
        "relevant to the methods employed and the problem domain addressed."
      ),

      heading2("2.1 Viola and Jones [1]: Haar Cascade Face Detection"),
      body(
        "Viola and Jones [1] introduced a seminal real-time face detection framework that " +
        "remains foundational in the field. Their method relies on three key innovations: " +
        "Haar-like features computed using an integral image representation for constant-time " +
        "feature evaluation; the AdaBoost learning algorithm for selecting the most " +
        "discriminative features from a large candidate pool; and a cascade classifier " +
        "architecture that rapidly rejects background regions, allocating computation only " +
        "to candidate face windows. The cascade structure allows detection at roughly 15 " +
        "frames per second on hardware available in 2001, making it the first practical " +
        "real-time face detector."
      ),
      body(
        "The framework achieved a true positive rate exceeding 90% with a false positive " +
        "rate of approximately 10\u207b\u2076 on the MIT+CMU frontal face dataset. This " +
        "work is directly applied in the inference pipeline of this project via OpenCV\u2019s " +
        "pre-trained haarcascade_frontalface_default.xml classifier, which implements the " +
        "cascade structure described by Viola and Jones. The scaleFactor, minNeighbors, " +
        "and minSize parameters exposed by OpenCV\u2019s detectMultiScale function " +
        "correspond directly to the cascade evaluation parameters introduced in [1]."
      ),

      heading2("2.2 LeCun et al. [2]: Convolutional Neural Networks"),
      body(
        "LeCun et al. [2] introduced LeNet-5, the convolutional neural network architecture " +
        "that established the fundamental operations underpinning virtually all modern image " +
        "recognition systems. Their work demonstrated that spatial feature hierarchies\u2014" +
        "learned end-to-end from raw pixels using gradient-based backpropagation\u2014achieve " +
        "superior recognition performance compared to hand-crafted feature pipelines. The " +
        "architecture alternates convolutional layers, which detect local spatial patterns " +
        "via learned filters, with subsampling (pooling) layers that provide spatial " +
        "invariance and progressive dimensionality reduction."
      ),
      body(
        "The principles introduced in [2]\u2014shared weights across spatial positions, local " +
        "receptive fields, and hierarchical feature abstraction\u2014are directly instantiated " +
        "in the CNN architecture of this project. The three-block convolutional structure " +
        "with progressively increasing filter counts (32\u219264\u2192128) and interleaved " +
        "MaxPooling layers mirrors the design philosophy of LeNet-5, scaled and adapted for " +
        "color face image classification."
      ),

      heading2("2.3 Nagrath et al. [3]: SSDMNV2"),
      body(
        "Nagrath et al. [3] proposed SSDMNV2, a two-stage system directly targeting the " +
        "same problem domain as this project: real-time face mask detection from video. " +
        "Their architecture combines Single Shot MultiBox Detector (SSD) for face " +
        "localization with MobileNetV2 as the classification backbone. Transfer learning " +
        "from ImageNet pre-trained weights was applied to adapt the backbone to mask " +
        "classification. SSDMNV2 achieved 92.64% accuracy on a dataset of approximately " +
        "1,300 images, with inference running at real-time frame rates."
      ),
      body(
        "The authors emphasize that SSD substantially outperforms Haar cascade detectors on " +
        "non-frontal faces and partially occluded subjects\u2014a known limitation of the " +
        "Viola-Jones framework [1]. This comparison provides a direct benchmark for the " +
        "present work: our custom CNN achieves 99.28% accuracy on a similarly sized dataset, " +
        "surpassing the 92.64% of SSDMNV2, though using a different face localization " +
        "strategy (Haar cascade vs. SSD)."
      ),

      heading2("2.4 Loey et al. [4]: YOLO-v2 with ResNet-50"),
      body(
        "Loey et al. [4] addressed a more granular version of the mask detection problem: " +
        "distinguishing between no mask, N95 respirators, and surgical masks. Their system " +
        "combines YOLO-v2 for end-to-end object detection with ResNet-50 as the feature " +
        "extraction backbone. The dataset comprised approximately 3,400 images with data " +
        "augmentation applied to combat class imbalance, achieving accuracy up to 99.49% on " +
        "a subset of the data."
      ),
      body(
        "This finding directly informed the augmentation pipeline used in this project " +
        "(random horizontal flips, rotations, and zoom). The multi-class framework of [4] " +
        "also highlights a key limitation of the binary approach taken here: a mask worn " +
        "incorrectly receives the same classification as a properly worn mask, motivating " +
        "multi-class extension as future work."
      ),

      // ═══════════════════════════════════════════════════════
      // 3. METHODOLOGY
      // ═══════════════════════════════════════════════════════
      heading1("3. Methodology"),

      heading2("3.1 Dataset"),
      body(
        "The dataset consists of 1,376 images divided into training (1,100 images) and test " +
        "(276 images) sets. Classes are balanced: 552 training images in the \u201cwith_mask\u201d " +
        "category and 548 in the \u201cwithout_mask\u201d category; 138 test images per class. " +
        "Images were sourced from publicly available face mask detection datasets and resized " +
        "to 96\u00d796 pixels during preprocessing. Figure 3 shows representative samples from " +
        "each class, and Figure 4 illustrates the dataset\u2019s balanced class distribution " +
        "across training and test splits."
      ),

      // Fig 3 — dataset samples
      figImg(`${FIG}/fig3_dataset_samples.png`, 500, 250),
      figCaption("Figure 3. Sample training images. Top row: \u201cWith Mask\u201d class (green border). " +
                 "Bottom row: \u201cWithout Mask\u201d class (red border). All images are 96\u00d796 pixels."),

      // Fig 4 — class distribution
      figImg(`${FIG}/fig4_dataset_distribution.png`, 460, 200),
      figCaption("Figure 4. Dataset class distribution. (a) Absolute image counts per class per split. " +
                 "(b) Class balance percentage. Both splits are near-perfectly balanced (~50/50)."),

      heading2("3.2 Data Preprocessing and Augmentation"),
      body(
        "Images are normalized by dividing pixel values by 255.0, scaling inputs to the [0,\u20091] " +
        "range. During training, data augmentation is applied using TensorFlow\u2019s built-in " +
        "preprocessing layers: random horizontal flips, random rotations (factor \u00b10.1 radians), " +
        "and random zoom (factor \u00b10.1). Augmentation increases effective dataset diversity and " +
        "reduces overfitting [2]. During inference, only normalization and resizing are applied."
      ),

      heading2("3.3 CNN Architecture"),
      body(
        "The model consists of three convolutional blocks with progressively increasing filter " +
        "counts (32\u219264\u2192128). Each Conv2D layer uses a 3\u00d73 kernel with ReLU activation " +
        "followed by a MaxPooling2D layer (2\u00d72 pool size). After the convolutional blocks, " +
        "feature maps are flattened and passed through a Dense(128, ReLU) layer, a Dropout(0.5) " +
        "layer for regularization, and a final Dense(1, Sigmoid) output layer for binary " +
        "classification. The model has 1,731,905 trainable parameters. Figure 5 illustrates " +
        "the full architecture."
      ),

      // Fig 5 — CNN architecture
      figImg(`${FIG}/fig5_cnn_architecture.png`, 560, 170),
      figCaption("Figure 5. CNN architecture diagram. Input images (96\u00d796\u00d73) pass through " +
                 "three Conv2D+MaxPool blocks, then a Dense(128)+Dropout(0.5) fully connected block, " +
                 "and finally a sigmoid output neuron producing the binary classification."),

      body("The layer-by-layer structure is as follows:"),
      bullet("Input: 96\u00d796\u00d73 (RGB image)"),
      bullet("Conv2D(32, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bullet("Conv2D(64, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bullet("Conv2D(128, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bullet("Flatten \u2192 Dense(128, ReLU) \u2192 Dropout(0.5) \u2192 Dense(1, Sigmoid)"),

      heading2("3.4 Training Configuration"),
      body("The model was trained with the following settings:"),
      bullet("Optimizer: Adam (learning rate 0.001)"),
      bullet("Loss function: Binary cross-entropy"),
      bullet("Batch size: 32; Maximum epochs: 15"),
      bullet("EarlyStopping: patience = 4, monitoring val_accuracy"),
      bullet("ModelCheckpoint: saves best weights by val_accuracy"),

      heading2("3.5 Inference Pipeline"),
      body(
        "The inference system (webcam_detection.py) uses OpenCV\u2019s Haar Cascade " +
        "classifier [1] to detect faces in each video frame. Detected bounding boxes are " +
        "filtered by minimum size (100\u00d7100 px), aspect ratio (0.75\u20131.35), and " +
        "proximity to frame edges to reduce false positives. Each valid face ROI is " +
        "converted BGR\u2192RGB, resized to 96\u00d796, and normalized before CNN " +
        "inference. Detections below 60% confidence are suppressed. Results are overlaid " +
        "with color-coded bounding boxes (green = Mask, red = No Mask) and confidence " +
        "labels. Figure 7 shows the complete inference pipeline."
      ),

      // Fig 7 — inference pipeline
      figImg(`${FIG}/fig7_inference_pipeline.png`, 540, 160),
      figCaption("Figure 7. Real-time inference pipeline. Each video frame passes through face " +
                 "detection, ROI validation, preprocessing, CNN classification, and a confidence " +
                 "gate (60%) before the annotated result is displayed."),

      heading2("3.6 Libraries Used"),
      bullet("TensorFlow 2.15.0 / Keras: model building, training, and inference"),
      bullet("OpenCV 4.8.1 (cv2): face detection, video capture, image processing"),
      bullet("NumPy: array and numerical operations"),
      bullet("Scikit-learn: classification report and confusion matrix"),
      bullet("Matplotlib: training curve and metric visualization"),
      body(
        "Note: haarcascade_frontalface_default.xml is bundled with OpenCV and requires " +
        "no separate download."
      ),

      // ═══════════════════════════════════════════════════════
      // 4. RESULTS
      // ═══════════════════════════════════════════════════════
      heading1("4. Results"),
      body(
        "The model trained for 15 epochs with early stopping. Training accuracy improved " +
        "from 79.91% at epoch\u20091 to 99.36% by epoch\u200915. Validation accuracy " +
        "peaked at 99.28% at epoch\u200910, at which point the best model weights were " +
        "saved. Figure\u20091 shows the full training and validation accuracy and loss curves."
      ),

      // Fig 1 — training curves
      figImg(`${FIG}/fig1_training_curves.png`, 520, 190),
      figCaption("Figure 1. Training and validation curves. (a) Accuracy (\u2025) over 15 epochs; " +
                 "the green dotted line marks the best epoch (10) at 99.28% validation accuracy. " +
                 "(b) Binary cross-entropy loss over the same period."),

      body(
        "On the held-out test set of 276 images, the best-epoch model achieved:"
      ),
      bullet("Test Accuracy: 99.28%"),
      bullet("Test Loss: < 0.05"),
      body(
        "The per-class classification metrics are shown in Figure\u20096, and the confusion " +
        "matrix is shown in Figure\u20092."
      ),

      // Fig 6 — classification metrics
      figImg(`${FIG}/fig6_classification_metrics.png`, 380, 220),
      figCaption("Figure 6. Per-class classification metrics (Precision, Recall, F1-Score) " +
                 "on the test set (n\u2009=\u2009276). Both classes achieve 0.993 across all " +
                 "three metrics, reflecting the near-perfect classification performance."),

      // Fig 2 — confusion matrix
      figImg(`${FIG}/fig2_confusion_matrix.png`, 300, 245),
      figCaption("Figure 2. Confusion matrix on the test set (n\u2009=\u2009276). " +
                 "Only 2 misclassifications occurred out of 276 predictions: 1 false positive " +
                 "and 1 false negative. Percentages in parentheses show per-class rates."),

      body(
        "In real-time inference testing on test_video.mp4, the system correctly labeled " +
        "masked and unmasked faces with color-coded bounding boxes and confidence scores, " +
        "demonstrating stable frame-by-frame detection at acceptable processing rates on " +
        "standard CPU hardware."
      ),

      // ═══════════════════════════════════════════════════════
      // 5. DISCUSSION
      // ═══════════════════════════════════════════════════════
      heading1("5. Discussion"),

      heading2("5.1 Strengths"),
      body(
        "The proposed system achieves near-perfect accuracy (99.28%) on a balanced binary " +
        "classification task, demonstrating that a modestly sized custom CNN trained from " +
        "scratch can be highly effective when the task is well-defined and the dataset is " +
        "balanced. The training curves (Figure\u20091) show rapid convergence without " +
        "significant overfitting\u2014training and validation losses remain closely aligned " +
        "throughout\u2014indicating that the Dropout(0.5) layer and augmentation pipeline " +
        "effectively regularized the model. The Viola-Jones face detector [1] provides fast " +
        "CPU-bound localization without requiring a GPU, making deployment accessible on " +
        "commodity hardware. Confidence threshold filtering (60%) further reduces false " +
        "annotations from spurious face detections."
      ),

      heading2("5.2 Limitations"),
      body(
        "The primary limitation is dataset scale and diversity: 1,376 images are modest " +
        "compared to large-scale benchmarks. The model may underperform on images with " +
        "extreme lighting, profile faces, or non-standard mask types such as transparent " +
        "shields. The Haar Cascade detector [1] struggles with non-frontal faces; as noted " +
        "by Nagrath et al. [3], SSD-based detectors substantially outperform Haar cascades " +
        "in realistic crowd scenarios. Additionally, the binary classification scheme does " +
        "not distinguish mask wearing quality\u2014a partially-worn mask receives the same " +
        "label as a correctly worn mask."
      ),

      heading2("5.3 Future Work"),
      body(
        "Several enhancements are viable. First, replacing the Haar Cascade detector with a " +
        "modern deep face detector (e.g., MTCNN or RetinaFace) would improve recall on " +
        "non-frontal faces. Second, extending to multi-class detection\u2014correctly worn, " +
        "incorrectly worn, no mask\u2014as demonstrated by Loey et al. [4] would increase " +
        "practical utility. Third, replacing the custom CNN with MobileNetV2 via transfer " +
        "learning, as used by Nagrath et al. [3], would improve generalization. Fourth, " +
        "training on a larger, more diverse dataset including varied ethnicities, age groups, " +
        "and lighting conditions would improve robustness and reduce demographic bias."
      ),

      // ═══════════════════════════════════════════════════════
      // 6. CONCLUSION
      // ═══════════════════════════════════════════════════════
      heading1("6. Conclusion"),
      body(
        "This paper presented a real-time face mask detection system combining a custom CNN " +
        "with OpenCV\u2019s Haar Cascade face detector. Trained on a balanced dataset of " +
        "1,376 images, the model achieved 99.28% accuracy on a test set of 276 images " +
        "(Figure\u20092), with only 2 misclassifications. The real-time inference pipeline " +
        "(Figure\u20097) successfully processes live video streams, providing instantaneous " +
        "visual feedback on mask compliance."
      ),
      body(
        "While strong on the test set, limitations in dataset diversity and face detector " +
        "robustness present clear opportunities for refinement. Future work incorporating " +
        "modern face detectors, transfer learning, and multi-class classification would " +
        "substantially enhance real-world applicability. This work demonstrates that a " +
        "compact CNN can solve binary face mask classification with near-human accuracy, " +
        "establishing a viable baseline for deployment in pandemic response, workplace " +
        "safety, and access control applications."
      ),

      // ═══════════════════════════════════════════════════════
      // REFERENCES
      // ═══════════════════════════════════════════════════════
      heading1("References"),
      ref(1,
        "P. Viola and M. Jones, \u201cRapid Object Detection using a Boosted Cascade of " +
        "Simple Features,\u201d in Proc. IEEE Conf. on Computer Vision and Pattern " +
        "Recognition (CVPR), Kauai, HI, USA, 2001, pp. 511\u2013518."
      ),
      ref(2,
        "Y. LeCun, L. Bottou, Y. Bengio, and P. Haffner, \u201cGradient-based learning " +
        "applied to document recognition,\u201d Proc. IEEE, vol. 86, no. 11, " +
        "pp. 2278\u20132324, Nov. 1998."
      ),
      ref(3,
        "P. Nagrath, R. Jain, A. Madan, R. Arora, P. Kataria, and J. Hemanth, " +
        "\u201cSSDMNV2: A real time DNN-based face mask detection system using single " +
        "shot multibox detector and MobileNetV2,\u201d Sustainable Cities and Society, " +
        "vol. 66, p. 102692, Mar. 2021."
      ),
      ref(4,
        "N. Loey, G. Manogaran, M. H. N. Taha, and N. E. M. Khalifa, \u201cFighting " +
        "against COVID-19: A novel deep learning model based on YOLO-v2 with ResNet-50 " +
        "for medical face mask detection,\u201d Sustainable Cities and Society, vol. 65, " +
        "p. 102600, Feb. 2021."
      ),

    ], // end children
  }], // end sections
});

Packer.toBuffer(doc).then((buffer) => {
  const out = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/Real_Time_Face_Mask_Detection_Report.docx";
  fs.writeFileSync(out, buffer);
  console.log("Report written:", out);
}).catch((err) => { console.error(err); process.exit(1); });
