const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  HeadingLevel, PageNumber, Footer, LevelFormat, BorderStyle,
  UnderlineType, TabStopType, TabStopPosition
} = require("C:/Users/bnthi/AppData/Roaming/npm/node_modules/docx");
const fs = require("fs");

// ---- helpers ----
const FONT = "Times New Roman";
const SZ = 24; // 12pt in half-points
const SZ_TITLE = 32; // 16pt
const LINE_SPACING = { line: 360, lineRule: "auto" }; // 1.5 spacing (240 = single)

function body(text, extra = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LINE_SPACING, before: 0, after: 120 },
    children: [new TextRun({ text, font: FONT, size: SZ, ...extra })],
  });
}

function bodyRuns(runs, extra = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LINE_SPACING, before: 0, after: 120 },
    children: runs,
    ...extra,
  });
}

function heading1(text) {
  return new Paragraph({
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true, allCaps: false })],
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

function blankLine() {
  return new Paragraph({ children: [new TextRun("")] });
}

function bulletItem(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LINE_SPACING, before: 0, after: 80 },
    numbering: { reference: "bullets", level: 0 },
    children: [new TextRun({ text, font: FONT, size: SZ })],
  });
}

function ref(num, text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { ...LINE_SPACING, before: 0, after: 120 },
    indent: { left: 720, hanging: 720 },
    children: [new TextRun({ text: `[${num}] ${text}`, font: FONT, size: SZ })],
  });
}

// ---- document ----
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
    ],
  },
  styles: {
    default: {
      document: { run: { font: FONT, size: SZ } },
    },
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
          children: [
            new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ }),
          ],
        })],
      }),
    },
    children: [

      // ── TITLE PAGE ──────────────────────────────────────────────────
      blankLine(),
      blankLine(),
      centered("Real-Time Face Mask Detection Using Convolutional Neural Networks", { bold: true, size: SZ_TITLE }),
      blankLine(),
      centered("Dieudonne Ruhorimbere", { bold: true }),
      centered("Student ID: 5237085"),
      centered("AI/CSC/DA 529 \u2013 Computer Vision"),
      centered("The Catholic University of America"),
      centered("Spring 2025"),
      blankLine(),
      blankLine(),

      // ── 1. INTRODUCTION ─────────────────────────────────────────────
      heading1("1. Introduction"),
      body(
        "The COVID-19 pandemic underscored the critical need for automated, scalable public health " +
        "enforcement tools. Face masks serve as a frontline defense against airborne pathogen " +
        "transmission, yet manual monitoring of mask compliance in crowded spaces such as airports, " +
        "hospitals, and schools is impractical at scale. This paper presents a real-time face mask " +
        "detection system that leverages Convolutional Neural Networks (CNNs) for binary image " +
        "classification\u2014distinguishing between individuals wearing and not wearing face " +
        "masks\u2014combined with the Viola-Jones face detection algorithm for localization."
      ),
      body(
        "Automated face mask detection has direct real-world impact in pandemic response, access " +
        "control, and workplace safety monitoring. By processing live video streams, the proposed " +
        "system enables instantaneous, non-invasive compliance checks without human intervention. " +
        "The system achieves 99.28% accuracy on a held-out test set of 276 images, demonstrating " +
        "its readiness for deployment in controlled environments."
      ),

      // ── 2. LITERATURE REVIEW ────────────────────────────────────────
      heading1("2. Literature Review"),
      body(
        "A substantial body of research informs both the face detection and classification components " +
        "of this work. The following four peer-reviewed papers are directly relevant to the methods " +
        "employed and the problem domain addressed."
      ),

      // [1] Viola & Jones
      heading2("2.1 Viola and Jones [1]: Haar Cascade Face Detection"),
      body(
        "Viola and Jones [1] introduced a seminal real-time face detection framework that remains " +
        "foundational in the field. Their method relies on three key innovations: Haar-like features " +
        "computed using an integral image representation for constant-time feature evaluation; the " +
        "AdaBoost learning algorithm for selecting the most discriminative features from a large " +
        "candidate pool; and a cascade classifier architecture that rapidly rejects background " +
        "regions, allocating computation only to candidate face windows. The cascade structure " +
        "allows detection at roughly 15 frames per second on hardware available in 2001, making it " +
        "the first practical real-time face detector."
      ),
      body(
        "The framework achieved a true positive rate exceeding 90% with a false positive rate of " +
        "approximately 10\u207b\u2076 on the MIT+CMU frontal face dataset, a benchmark that was " +
        "state-of-the-art at the time. Crucially, it requires no GPU and runs efficiently on CPU, " +
        "which aligns with the accessibility goals of the present system. This work is directly " +
        "applied in the inference pipeline of this project via OpenCV's pre-trained " +
        "haarcascade_frontalface_default.xml classifier, which implements the cascade structure " +
        "described by Viola and Jones. The scaleFactor, minNeighbors, and minSize parameters " +
        "exposed by OpenCV's detectMultiScale function correspond directly to the cascade " +
        "evaluation parameters introduced in [1]."
      ),

      // [2] LeCun
      heading2("2.2 LeCun et al. [2]: Convolutional Neural Networks"),
      body(
        "LeCun et al. [2] introduced LeNet-5, the convolutional neural network architecture that " +
        "established the fundamental operations underpinning virtually all modern image recognition " +
        "systems. Their work demonstrated that spatial feature hierarchies\u2014learned " +
        "end-to-end from raw pixels using gradient-based backpropagation\u2014achieve superior " +
        "recognition performance compared to hand-crafted feature pipelines. The architecture " +
        "alternates convolutional layers, which detect local spatial patterns via learned " +
        "filters, with subsampling (pooling) layers that provide spatial invariance and " +
        "progressive dimensionality reduction."
      ),
      body(
        "Applied to handwritten digit recognition on the MNIST dataset, LeNet-5 achieved error " +
        "rates below 1%, substantially outperforming contemporary methods. The principles " +
        "introduced in [2]\u2014shared weights across spatial positions, local receptive fields, " +
        "and hierarchical feature abstraction\u2014are directly instantiated in the CNN " +
        "architecture of this project. Specifically, the three-block convolutional structure " +
        "with progressively increasing filter counts (32\u2192 64\u2192128) and interleaved " +
        "MaxPooling layers mirrors the design philosophy of LeNet-5, scaled and adapted for " +
        "color (RGB) face image classification."
      ),

      // [3] Nagrath
      heading2("2.3 Nagrath et al. [3]: SSDMNV2"),
      body(
        "Nagrath et al. [3] proposed SSDMNV2, a two-stage system directly targeting the same " +
        "problem domain as this project: real-time face mask detection from video. Their " +
        "architecture combines Single Shot MultiBox Detector (SSD) for face localization with " +
        "MobileNetV2 as the classification backbone. MobileNetV2 is a lightweight convolutional " +
        "architecture designed for mobile deployment, using depthwise separable convolutions to " +
        "drastically reduce parameter count while maintaining representational capacity. Transfer " +
        "learning from ImageNet pre-trained weights was applied to adapt the backbone to mask " +
        "classification."
      ),
      body(
        "SSDMNV2 achieved 92.64% accuracy on a dataset of approximately 1,300 images across two " +
        "classes (with mask, without mask), with inference running at real-time frame rates. The " +
        "authors emphasize that SSD substantially outperforms Haar cascade detectors on non-frontal " +
        "faces and partially occluded subjects\u2014a known limitation of the Viola-Jones " +
        "framework [1]. This comparison provides a direct benchmark for the present work: our " +
        "custom CNN from scratch achieves 99.28% accuracy on a similarly sized dataset, " +
        "surpassing the 92.64% of SSDMNV2, though the two architectures differ in face " +
        "localization strategy (Haar cascade vs. SSD) and training approach (from scratch " +
        "vs. transfer learning). The use of transfer learning in [3] motivates the discussion " +
        "of MobileNetV2 as a future enhancement in Section 5.3."
      ),

      // [4] Loey
      heading2("2.4 Loey et al. [4]: YOLO-v2 with ResNet-50"),
      body(
        "Loey et al. [4] addressed a more granular version of the mask detection problem: " +
        "distinguishing between no mask, N95 respirators, and surgical masks\u2014a three-class " +
        "classification task. Their system combines YOLO-v2 (You Only Look Once, version 2) for " +
        "end-to-end object detection with ResNet-50 as the feature extraction backbone. The " +
        "dataset comprised approximately 3,400 images with data augmentation applied to " +
        "combat class imbalance and limited data."
      ),
      body(
        "Loey et al. reported accuracy up to 99.49% on a subset of the dataset, and explored " +
        "performance across different training set sizes, confirming that augmentation strategies " +
        "are critical for generalizing from small datasets. This finding directly informed the " +
        "augmentation pipeline used in this project (random horizontal flips, rotations, and " +
        "zoom). The multi-class framework of [4] also highlights a key limitation of the binary " +
        "approach taken here: a mask worn incorrectly (e.g., below the nose) receives the same " +
        "classification as a properly worn mask, reducing practical utility compared to the " +
        "finer-grained system of Loey et al. This motivates multi-class extension as future work."
      ),

      // ── 3. METHODOLOGY ──────────────────────────────────────────────
      heading1("3. Methodology"),

      heading2("3.1 Dataset"),
      body(
        "The dataset consists of 1,376 images divided into training (1,100 images) and test " +
        "(276 images) sets. Classes are balanced: 552 training images in the \u201cwith_mask\u201d " +
        "category and 548 in the \u201cwithout_mask\u201d category; 138 test images per class. " +
        "Images were sourced from publicly available face mask detection datasets. All images " +
        "were resized to 96\u00d796 pixels during preprocessing."
      ),

      heading2("3.2 Data Preprocessing and Augmentation"),
      body(
        "Images are normalized by dividing pixel values by 255.0, scaling inputs to the [0, 1] " +
        "range expected by the network. During training, data augmentation is applied using " +
        "TensorFlow\u2019s built-in preprocessing layers: random horizontal flips, random " +
        "rotations (factor \u00b10.1 radians), and random zoom (factor \u00b10.1). Augmentation " +
        "increases effective dataset diversity and reduces overfitting [2]. During inference, " +
        "only normalization and resizing are applied\u2014no augmentation."
      ),

      heading2("3.3 CNN Architecture"),
      body(
        "The model consists of three convolutional blocks with progressively increasing filter " +
        "counts (32 \u2192 64 \u2192 128), each Conv2D layer using a 3\u00d73 kernel and ReLU " +
        "activation, followed by a MaxPooling2D layer with a 2\u00d72 pool size. After the " +
        "convolutional blocks, the feature maps are flattened and passed through a Dense(128) " +
        "layer with ReLU activation, a Dropout(0.5) layer for regularization, and a final " +
        "Dense(1) layer with sigmoid activation for binary classification. The total model " +
        "has 1,731,905 trainable parameters."
      ),
      body("The layer structure is as follows:"),
      bulletItem("Input: 96\u00d796\u00d73 (RGB image)"),
      bulletItem("Conv2D(32, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bulletItem("Conv2D(64, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bulletItem("Conv2D(128, 3\u00d73, ReLU) \u2192 MaxPooling2D(2\u00d72)"),
      bulletItem("Flatten \u2192 Dense(128, ReLU) \u2192 Dropout(0.5) \u2192 Dense(1, Sigmoid)"),

      heading2("3.4 Training Configuration"),
      body("The model was trained with the following settings:"),
      bulletItem("Optimizer: Adam (default learning rate 0.001)"),
      bulletItem("Loss function: Binary cross-entropy"),
      bulletItem("Metric: Accuracy"),
      bulletItem("Batch size: 32"),
      bulletItem("Maximum epochs: 15"),
      bulletItem("EarlyStopping callback: patience = 4, monitoring val_accuracy"),
      bulletItem("ModelCheckpoint: saves best weights by val_accuracy"),

      heading2("3.5 Inference Pipeline"),
      body(
        "The inference system (webcam_detection.py) uses OpenCV\u2019s Haar Cascade " +
        "classifier [1] to detect faces in each video frame via the " +
        "detectMultiScale function with scaleFactor = 1.1, minNeighbors = 8, and " +
        "minSize = (100, 100). Detected bounding boxes are filtered by minimum size, " +
        "aspect ratio (0.75\u20131.35), and proximity to frame edges to reduce false " +
        "positives. Each valid face region of interest (ROI) is converted from BGR to " +
        "RGB color space, resized to 96\u00d796 pixels, and normalized. Detections below " +
        "60% confidence are suppressed. Results are overlaid on the frame with " +
        "color-coded bounding boxes (green = Mask, red = No Mask) and confidence " +
        "percentage labels."
      ),

      heading2("3.6 Libraries Used"),
      body("The following libraries were used in this project:"),
      bulletItem("TensorFlow 2.15.0 / Keras: model building, training, and inference"),
      bulletItem("OpenCV 4.8.1 (cv2): face detection, video capture, and image processing"),
      bulletItem("NumPy: array and numerical operations"),
      bulletItem("Scikit-learn: classification report and confusion matrix evaluation"),
      bulletItem("Matplotlib: training curve visualization"),
      body(
        "Note: The haarcascade_frontalface_default.xml classifier is bundled with OpenCV " +
        "and does not require a separate download."
      ),

      // ── 4. RESULTS ──────────────────────────────────────────────────
      heading1("4. Results"),
      body(
        "The model trained for 15 epochs with early stopping monitored on validation " +
        "accuracy. Training accuracy improved from 79.91% at epoch 1 to 99.36% by " +
        "epoch 15. Validation accuracy peaked at 99.28% at epoch 10, at which point " +
        "the best model weights were saved by the ModelCheckpoint callback."
      ),
      body(
        "On the held-out test set of 276 images, the saved best-epoch model achieved a " +
        "test accuracy of 99.28% with a correspondingly low test loss. The per-class " +
        "classification metrics are summarized below:"
      ),
      bulletItem("With Mask \u2013 Precision: 0.99, Recall: 0.99, F1-score: 0.99, Support: 138"),
      bulletItem("Without Mask \u2013 Precision: 0.99, Recall: 0.99, F1-score: 0.99, Support: 138"),
      bulletItem("Weighted Average \u2013 Precision: 0.99, Recall: 0.99, F1-score: 0.99"),
      body(
        "The confusion matrix revealed only 2 misclassifications out of 276 test " +
        "images\u2014one false positive (no-mask classified as mask) and one false " +
        "negative (mask classified as no mask). This near-perfect performance on the " +
        "balanced test set indicates that the CNN learned highly discriminative " +
        "representations for the binary classification task."
      ),
      body(
        "In real-time inference testing on the test_video.mp4 file, the system " +
        "correctly labeled masked and unmasked faces with appropriate color-coded " +
        "bounding boxes and confidence scores. Detection was stable across frames " +
        "at acceptable processing rates, confirming the system\u2019s suitability " +
        "for live video applications on standard hardware."
      ),

      // ── 5. DISCUSSION ───────────────────────────────────────────────
      heading1("5. Discussion"),

      heading2("5.1 Strengths"),
      body(
        "The proposed system achieves near-perfect accuracy (99.28%) on a balanced " +
        "binary classification task, demonstrating that a modestly sized custom CNN " +
        "trained from scratch can be highly effective when the task is well-defined " +
        "and the dataset is balanced. The Viola-Jones face detector [1] provides " +
        "fast CPU-bound face localization without requiring a GPU, making deployment " +
        "accessible on commodity hardware at minimal cost. The end-to-end pipeline " +
        "from raw video input to labeled output requires no manual feature engineering, " +
        "consistent with the data-driven paradigm established by LeCun et al. [2]. " +
        "The confidence threshold filtering (60% minimum) significantly reduces false " +
        "positive mask/no-mask annotations from spurious or partial face detections."
      ),

      heading2("5.2 Limitations"),
      body(
        "The primary limitation is dataset scale and diversity: 1,376 images are modest " +
        "compared to large-scale benchmarks used in production systems. The model was " +
        "trained on a relatively uniform set of frontal face images and may underperform " +
        "on subjects with occlusion, extreme lighting conditions, profile or angled " +
        "faces, or non-standard mask types such as transparent face shields or " +
        "partially worn masks. The Haar Cascade detector [1] is known to struggle with " +
        "non-frontal faces and small face regions; as noted by Nagrath et al. [3], " +
        "SSD-based detectors substantially outperform Haar cascades in realistic crowd " +
        "scenarios. Additionally, the binary classification scheme (mask vs. no mask) " +
        "does not distinguish mask wearing quality: a mask worn below the nose receives " +
        "the same label as a correctly worn mask, reducing practical enforcement utility."
      ),

      heading2("5.3 Future Work"),
      body(
        "Several enhancements are viable directions for future work. First, replacing the " +
        "Haar Cascade face detector with a modern deep learning-based detector " +
        "(e.g., MTCNN or RetinaFace) would substantially improve recall on non-frontal " +
        "and partially occluded faces. Second, extending the system to multi-class " +
        "detection\u2014correctly worn, incorrectly worn, and no mask\u2014as demonstrated " +
        "by Loey et al. [4] would increase practical utility in real enforcement " +
        "scenarios. Third, replacing the custom CNN with a lightweight pre-trained " +
        "backbone such as MobileNetV2, as employed by Nagrath et al. [3], would " +
        "leverage transfer learning from ImageNet to improve generalization from " +
        "small datasets. Fourth, integrating the detection pipeline with an alerting " +
        "or access control system would enable real-world deployment. Finally, " +
        "training on a more diverse dataset encompassing varied ethnicities, age " +
        "groups, lighting conditions, and mask types would improve robustness and " +
        "reduce demographic bias in detection performance."
      ),

      // ── 6. CONCLUSION ───────────────────────────────────────────────
      heading1("6. Conclusion"),
      body(
        "This paper presented a real-time face mask detection system combining a " +
        "custom Convolutional Neural Network with OpenCV\u2019s Haar Cascade face " +
        "detector. The CNN was trained on a balanced dataset of 1,376 images and " +
        "achieved 99.28% accuracy on a held-out test set of 276 images, producing " +
        "only 2 misclassifications. The real-time inference pipeline successfully " +
        "processes live video streams, providing instantaneous visual feedback on " +
        "mask compliance through color-coded bounding boxes and confidence labels."
      ),
      body(
        "While the system demonstrates strong performance on its test set, limitations " +
        "in dataset diversity, face detector robustness, and binary classification " +
        "granularity present clear opportunities for refinement. Future work " +
        "incorporating modern deep face detectors, transfer learning with lightweight " +
        "backbones, and multi-class classification frameworks would substantially " +
        "enhance real-world applicability. This work demonstrates that a compact, " +
        "from-scratch CNN can solve binary face mask classification with near-human " +
        "accuracy, establishing a viable baseline for deployment in pandemic response, " +
        "workplace safety, and access control applications."
      ),

      // ── REFERENCES ──────────────────────────────────────────────────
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

    ],
  }],
});

Packer.toBuffer(doc).then((buffer) => {
  const outPath = "C:/Users/bnthi/OneDrive/Desktop/Real time face mask detection/Real_Time_Face_Mask_Detection_Report.docx";
  fs.writeFileSync(outPath, buffer);
  console.log("Report written to:", outPath);
}).catch((err) => {
  console.error("Error:", err);
  process.exit(1);
});
