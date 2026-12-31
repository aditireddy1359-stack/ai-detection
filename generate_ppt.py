import sys
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_deck(output_path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    NAVY = RGBColor(15, 23, 42)        # #0f172a
    CARD_BG = RGBColor(248, 250, 252)  # #f8fafc
    BORDER_COL = RGBColor(226, 232, 240)
    PRIMARY = RGBColor(30, 64, 175)     # #1e40af
    ACCENT = RGBColor(124, 58, 237)     # #7c3aed
    TEXT_DARK = RGBColor(30, 41, 59)    # #1e293b
    TEXT_MUTED = RGBColor(100, 116, 139) # #64748b
    WHITE = RGBColor(255, 255, 255)
    LIGHT_BLUE = RGBColor(239, 246, 255)

    blank_layout = prs.slide_layouts[6]

    def add_header(slide, title_text, category="SEMINAR PRESENTATION"):
        # Header banner
        header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(1.1))
        tf = header_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        p0 = tf.paragraphs[0]
        p0.text = category.upper()
        p0.font.size = Pt(11)
        p0.font.bold = True
        p0.font.color.rgb = ACCENT
        
        p1 = tf.add_paragraph()
        p1.text = title_text
        p1.font.size = Pt(24)
        p1.font.bold = True
        p1.font.color.rgb = NAVY

    # ==========================================
    # SLIDE 1: Title Slide
    # ==========================================
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.color.rgb = NAVY

    # Decorative accent card
    card1 = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(1.0), Inches(11.333), Inches(5.5))
    card1.fill.solid()
    card1.fill.fore_color.rgb = RGBColor(30, 41, 59)
    card1.line.color.rgb = RGBColor(51, 65, 85)

    tbox1 = s1.shapes.add_textbox(Inches(1.5), Inches(1.4), Inches(10.333), Inches(4.8))
    tf1 = tbox1.text_frame
    tf1.word_wrap = True

    p = tf1.paragraphs[0]
    p.text = "COMPUTER ENGINEERING DEPARTMENT • SEMINAR"
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = RGBColor(167, 139, 250)

    p = tf1.add_paragraph()
    p.text = "AI Deepfake & Person Detection System"
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.space_after = Pt(8)

    p = tf1.add_paragraph()
    p.text = "A Comprehensive Review of Deep Learning Detection Architectures, Environmental Robustness, & Research Gaps"
    p.font.size = Pt(15)
    p.font.color.rgb = RGBColor(203, 213, 225)
    p.space_after = Pt(28)

    p = tf1.add_paragraph()
    p.text = "Presented by: Aditi Gangareddy Bhupatwar  |  Roll No: CS2208"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = WHITE

    p = tf1.add_paragraph()
    p.text = "Class: Second Year (SE), Division B (Batch B1)"
    p.font.size = Pt(13)
    p.font.color.rgb = RGBColor(148, 163, 184)

    p = tf1.add_paragraph()
    p.text = "Institution: JSPM's Rajarshi Shahu College of Engineering (RSCOE)"
    p.font.size = Pt(13)
    p.font.color.rgb = RGBColor(148, 163, 184)

    p = tf1.add_paragraph()
    p.text = "Academic Year: 2026–2027"
    p.font.size = Pt(13)
    p.font.color.rgb = RGBColor(148, 163, 184)

    # ==========================================
    # SLIDE 2: Domain Overview
    # ==========================================
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, "Domain Overview: AI, Machine Learning & Computer Vision", "1. DOMAIN OVERVIEW")

    cards_data = [
        ("Core Domain Landscape", "Artificial Intelligence & Applied Data Science", [
            "Intersection of high-throughput visual data processing and deep neural networks.",
            "Transforms raw, high-dimensional CCTV / video streams into structured object metrics.",
            "Transitions tasks from basic image classification to real-time spatial bounding box regression."
        ]),
        ("Key Architectural Paradigms", "Deep Learning Detector Families", [
            "Convolutional Backbones (ResNet, DarkNet) for hierarchical spatial feature extraction.",
            "Multi-Scale Feature Pyramids (FPN, BiFPN) for detecting small, distant, and partial objects.",
            "Attention-based Vision Transformers (DETR, RT-DETR) for global context and end-to-end detection."
        ]),
        ("Operational Objective", "Targeted Vision Challenges", [
            "Targeting complex real-world variables: partial occlusion, crowded scenes, and changing illumination.",
            "Balancing heavy model accuracy vs. real-time frame rates (30+ FPS) on edge computing hardware.",
            "Ensuring deployment readiness with strict video retention limits and privacy-by-design standards."
        ])
    ]

    for i, (tag, title, bullets) in enumerate(cards_data):
        left = Inches(0.8 + i * 4.0)
        c = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(1.8), Inches(3.7), Inches(4.9))
        c.fill.solid()
        c.fill.fore_color.rgb = CARD_BG
        c.line.color.rgb = BORDER_COL

        tb = s2.shapes.add_textbox(left + Inches(0.25), Inches(2.0), Inches(3.2), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True
        
        p = tf.paragraphs[0]
        p.text = tag.upper()
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = PRIMARY
        
        p = tf.add_paragraph()
        p.text = title
        p.font.size = Pt(15)
        p.font.bold = True
        p.font.color.rgb = NAVY
        p.space_after = Pt(14)

        for b in bullets:
            p = tf.add_paragraph()
            p.text = "• " + b
            p.font.size = Pt(11)
            p.font.color.rgb = TEXT_DARK
            p.space_after = Pt(8)

    # ==========================================
    # SLIDE 3: Literature Survey (Part 1 - Classic & One-Stage Detectors)
    # ==========================================
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, "Literature Survey: Landmark Detection Architectures", "2. REVIEW & LITERATURE SURVEY")

    rows_data_1 = [
        ("Redmon et al. (2016)", "YOLO: Unified, Real-Time Object Detection", "Single-stage detector predicting bounding boxes and classes in one forward pass.", "Struggles with small, distant, or closely aggregated targets in dense scenes."),
        ("Ren et al. (2015)", "Faster R-CNN: Towards Real-Time Detection", "Pioneered Region Proposal Networks (RPN) paired with CNN detector head.", "Two-stage proposal mechanism incurs high inference latency and computational cost."),
        ("Liu et al. (2016)", "SSD: Single Shot MultiBox Detector", "Multi-scale feature maps for simultaneous detection at varying resolutions.", "Recall drops significantly for small or heavily occluded persons at a distance."),
        ("Bochkovskiy et al. (2020)", "YOLOv4: Optimal Speed & Accuracy", "Incorporated bag-of-freebies, CSPDarknet53, and PANet path aggregation.", "Accuracy degrades when subjected to strong video compression or motion blur."),
        ("Nguyen et al. (2016)", "Human Detection from Images & Videos", "Extensive survey of early human descriptors (HOG, DPM, Haar) & benchmarks.", "Predates modern lightweight YOLO/Transformer edge deployment pipelines.")
    ]

    tbl_shape = s3.shapes.add_table(6, 4, Inches(0.8), Inches(1.8), Inches(11.733), Inches(4.8))
    table = tbl_shape.table
    table.columns[0].width = Inches(2.2)
    table.columns[1].width = Inches(3.2)
    table.columns[2].width = Inches(3.3)
    table.columns[3].width = Inches(3.033)

    headers = ["Author / Year", "Model / Focus", "Key Contribution", "Identified Limitation"]
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.bold = True
        p.font.size = Pt(12)
        p.font.color.rgb = WHITE

    for row_idx, r_data in enumerate(rows_data_1):
        for col_idx, text in enumerate(r_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if row_idx % 2 == 0 else CARD_BG
            p = cell.text_frame.paragraphs[0]
            p.text = text
            p.font.size = Pt(10)
            p.font.color.rgb = TEXT_DARK

    # ==========================================
    # SLIDE 4: Literature Survey (Part 2 - Modern, Anchor-Free & Transformers)
    # ==========================================
    s4 = prs.slides.add_slide(blank_layout)
    add_header(s4, "Literature Survey: Modern Anchor-Free & Transformer Models", "2. REVIEW & LITERATURE SURVEY (CONT.)")

    rows_data_2 = [
        ("Tan, Pang & Le (2020)", "EfficientDet: Scalable Detection", "Weighted BiFPN and compound scaling across backbone, resolution, and box head.", "Optimal compound scaling parameter strongly tied to target GPU hardware limits."),
        ("Tian et al. (2019) / Zhou (2019)", "FCOS & CenterNet (Anchor-Free)", "Predicts objects as keypoints/per-pixel locations without predefined anchor boxes.", "Struggles with center-point disambiguation in dense, overlapping crowds."),
        ("Zhao et al. (2024)", "RT-DETR (Real-Time DETR)", "Transformer architecture with intra-scale interaction beating YOLOs in real-time.", "Demands high GPU memory bandwidth during batch frame processing."),
        ("Shao et al. (2018)", "CrowdHuman Benchmark", "High-density crowd dataset explicitly targeting occlusion and overlapping bodies.", "Models trained purely on benchmark fail to generalize to low-angle CCTV angles."),
        ("Masykuroh et al. (2026)", "Video Compression Quality Impact", "Benchmarked detector accuracy degradation across varying video compression bitrates.", "Focuses broadly on object classes without granular human recall trade-offs.")
    ]

    tbl_shape2 = s4.shapes.add_table(6, 4, Inches(0.8), Inches(1.8), Inches(11.733), Inches(4.8))
    table2 = tbl_shape2.table
    table2.columns[0].width = Inches(2.2)
    table2.columns[1].width = Inches(3.2)
    table2.columns[2].width = Inches(3.3)
    table2.columns[3].width = Inches(3.033)

    for j, h in enumerate(headers):
        cell = table2.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.bold = True
        p.font.size = Pt(12)
        p.font.color.rgb = WHITE

    for row_idx, r_data in enumerate(rows_data_2):
        for col_idx, text in enumerate(r_data):
            cell = table2.cell(row_idx + 1, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if row_idx % 2 == 0 else CARD_BG
            p = cell.text_frame.paragraphs[0]
            p.text = text
            p.font.size = Pt(10)
            p.font.color.rgb = TEXT_DARK

    # ==========================================
    # SLIDE 5: Comparative Analysis of Detector Families
    # ==========================================
    s5 = prs.slides.add_slide(blank_layout)
    add_header(s5, "Comparative Analysis: Detector Families & Architectural Trade-offs", "2. REVIEW & COMPARATIVE STUDY")

    fam_data = [
        ("Two-Stage Detectors", "Faster R-CNN / Mask R-CNN", "Superior localization accuracy & RPN box proposals.", "High latency (>100ms), computationally prohibitive for live edge camera streams.", "High-security offline forensic auditing."),
        ("Single-Stage Detectors", "YOLO Family (v4/v7/v8), SSD", "Exceptional inference speed (30–90+ FPS), lightweight model variants.", "Higher false negative rate on small, heavily occluded, or distant persons.", "Live real-time campus & perimeter monitoring."),
        ("Anchor-Free Detectors", "FCOS, CenterNet, YOLOX", "Eliminates anchor tuning and complex IoU heuristic matching.", "Sensitive to feature resolution; can miss overlapping individuals.", "Resource-constrained edge IoT devices."),
        ("Transformer Detectors", "RT-DETR, Deformable DETR", "Global self-attention, end-to-end NMS-free box decoding.", "Higher memory footprint; requires extensive pre-training data.", "High-throughput smart-city video analytics.")
    ]

    for i, (fam_name, models, pros, cons, role) in enumerate(fam_data):
        left = Inches(0.8 + i * 3.0)
        c = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(1.8), Inches(2.8), Inches(4.9))
        c.fill.solid()
        c.fill.fore_color.rgb = CARD_BG
        c.line.color.rgb = BORDER_COL

        tb = s5.shapes.add_textbox(left + Inches(0.18), Inches(1.95), Inches(2.44), Inches(4.6))
        tf = tb.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = fam_name
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = PRIMARY
        p.space_after = Pt(2)

        p = tf.add_paragraph()
        p.text = models
        p.font.size = Pt(10)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(10)

        p = tf.add_paragraph()
        p.text = "Key Strength:"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = NAVY
        p = tf.add_paragraph()
        p.text = pros
        p.font.size = Pt(10)
        p.font.color.rgb = TEXT_DARK
        p.space_after = Pt(8)

        p = tf.add_paragraph()
        p.text = "Primary Limitation:"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = RGBColor(220, 38, 38)
        p = tf.add_paragraph()
        p.text = cons
        p.font.size = Pt(10)
        p.font.color.rgb = TEXT_DARK
        p.space_after = Pt(8)

        p = tf.add_paragraph()
        p.text = "Ideal Deployment:"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = ACCENT
        p = tf.add_paragraph()
        p.text = role
        p.font.size = Pt(10)
        p.font.color.rgb = TEXT_DARK

    # ==========================================
    # SLIDE 6: Research Gap
    # ==========================================
    s6 = prs.slides.add_slide(blank_layout)
    add_header(s6, "Identified Research Gaps in Contemporary Visual Detection", "3. RESEARCH GAP")

    gaps = [
        ("GAP 1: Benchmark vs. Real-World Domain Discrepancy", 
         "Current models are ranked primarily on clean, standardized academic datasets (MS COCO, Pascal VOC). There is a critical lack of empirical evaluation on real-world surveillance video involving low-angle CCTV, motion blur, and non-ideal campus views."),
        ("GAP 2: Degradation Under Heavy Occlusion & Crowds", 
         "While single-stage detectors excel on isolated subjects, their recall and precision drop dramatically in crowded environments where individuals overlap and present minimal visible features."),
        ("GAP 3: Missing Holistic Multi-Metric Optimization", 
         "Existing research overwhelmingly focuses on mean Average Precision (mAP) alone, neglecting the essential three-way trade-off between mAP vs. Real-time Inference Latency (FPS) vs. Edge Model Size (MB)."),
        ("GAP 4: Vulnerability to Video Compression & Bandwidth Constraints", 
         "Surveillance systems transmit video over constrained networks using H.264/H.265 compression. Very few studies benchmark detection robustness under varying bitrates and compression artifacts."),
        ("GAP 5: Privacy-by-Design Governance Integration", 
         "Existing detection pipelines treat person detection strictly as a localization problem, rarely incorporating automated identity obfuscation, secure video handling, and ethical retention compliance.")
    ]

    for i, (g_title, g_desc) in enumerate(gaps):
        top = Inches(1.8 + i * 1.0)
        c = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), top, Inches(11.733), Inches(0.88))
        c.fill.solid()
        c.fill.fore_color.rgb = CARD_BG
        c.line.color.rgb = BORDER_COL

        # Left indicator bar
        bar = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), top, Inches(0.15), Inches(0.88))
        bar.fill.solid()
        bar.fill.fore_color.rgb = ACCENT if i % 2 == 0 else PRIMARY
        bar.line.fill.background()

        tb = s6.shapes.add_textbox(Inches(1.15), top + Inches(0.08), Inches(11.2), Inches(0.72))
        tf = tb.text_frame
        tf.word_wrap = True
        
        p = tf.paragraphs[0]
        p.text = g_title
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = NAVY
        
        p = tf.add_paragraph()
        p.text = g_desc
        p.font.size = Pt(10)
        p.font.color.rgb = TEXT_DARK

    # ==========================================
    # SLIDE 7: Future Scope
    # ==========================================
    s7 = prs.slides.add_slide(blank_layout)
    add_header(s7, "Future Scope: Advancing Detection Reliability & Edge Intelligence", "4. FUTURE SCOPE")

    future_data = [
        ("Edge Model Compression & Quantization", [
            "Implementation of post-training INT8 and FP16 quantization.",
            "Structural pruning and knowledge distillation to shrink model footprint.",
            "Deploying accelerated inference via NVIDIA TensorRT and ONNX Runtime on edge devices (Jetson Nano, Raspberry Pi)."
        ]),
        ("Multi-Modal Sensor Fusion", [
            "Integrating optical (RGB) cameras with Thermal Infrared (TIR) sensors.",
            "Overcoming complete night-time darkness, thick smoke, and shadow artifacts.",
            "Cross-spectral attention mechanisms for robust all-weather monitoring."
        ]),
        ("Temporal Tracking & Trajectory Modeling", [
            "Coupling spatial detection heads with multi-object trackers (ByteTrack, DeepSORT).",
            "Eliminating ID switches and maintaining target identity across severe occlusion.",
            "Predictive trajectory modeling to recover lost tracks in crowded corridors."
        ]),
        ("Privacy-Preserving Visual Analytics", [
            "In-stream real-time anonymization (automated face and license plate blurring).",
            "Federated learning across decentralized cameras without uploading raw footage.",
            "Hardcoded data minimization and policy-compliant automated video retention."
        ])
    ]

    for i, (title, points) in enumerate(future_data):
        col = i % 2
        row = i // 2
        left = Inches(0.8 + col * 6.0)
        top = Inches(1.8 + row * 2.6)

        c = s7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(5.7), Inches(2.35))
        c.fill.solid()
        c.fill.fore_color.rgb = CARD_BG
        c.line.color.rgb = BORDER_COL

        tb = s7.shapes.add_textbox(left + Inches(0.25), top + Inches(0.18), Inches(5.2), Inches(2.0))
        tf = tb.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = f"0{i+1}.  {title}"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = PRIMARY
        p.space_after = Pt(8)

        for pt in points:
            p = tf.add_paragraph()
            p.text = "• " + pt
            p.font.size = Pt(10.5)
            p.font.color.rgb = TEXT_DARK
            p.space_after = Pt(4)

    # ==========================================
    # SLIDE 8: Problem Statement & Objectives
    # ==========================================
    s8 = prs.slides.add_slide(blank_layout)
    add_header(s8, "Formal Problem Statement & Key Project Objectives", "5. PROBLEM STATEMENT")

    # Big Quote Card
    quote_card = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.8), Inches(11.733), Inches(1.8))
    quote_card.fill.solid()
    quote_card.fill.fore_color.rgb = LIGHT_BLUE
    quote_card.line.color.rgb = RGBColor(191, 219, 254)

    q_tb = s8.shapes.add_textbox(Inches(1.1), Inches(1.95), Inches(11.1), Inches(1.5))
    q_tf = q_tb.text_frame
    q_tf.word_wrap = True

    p = q_tf.paragraphs[0]
    p.text = "PROBLEM STATEMENT"
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = PRIMARY

    p = q_tf.add_paragraph()
    p.text = '"To design, benchmark, and experimentally evaluate an AI-driven vision detection framework that reliably localizes subjects under adverse surveillance conditions (severe occlusion, low-light illumination, and varying video compression) while achieving an optimal balance between mean Average Precision (mAP), real-time inference latency (>= 30 FPS), and model size on resource-constrained hardware."'
    p.font.size = Pt(13.5)
    p.font.bold = True
    p.font.color.rgb = NAVY

    # 3 Objective Cards below
    obj_cards = [
        ("Objective 1: Controlled Benchmarking", "Evaluate one-stage (YOLO series), two-stage (Faster R-CNN), and transformer-based (RT-DETR) models under identical dataset splits and confidence thresholds."),
        ("Objective 2: Environmental Stress Testing", "Quantify detection degradation across occlusion levels, distance scales, night-time lighting, and varying video compression bitrates (H.264/H.265)."),
        ("Objective 3: Evidence-Based Model Selection", "Deliver empirical selection criteria determining which model achieves optimal FPS-to-mAP trade-off for campus surveillance and edge deployments.")
    ]

    for i, (o_title, o_desc) in enumerate(obj_cards):
        left = Inches(0.8 + i * 4.0)
        c = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(3.85), Inches(3.7), Inches(2.8))
        c.fill.solid()
        c.fill.fore_color.rgb = CARD_BG
        c.line.color.rgb = BORDER_COL

        tb = s8.shapes.add_textbox(left + Inches(0.2), Inches(4.0), Inches(3.3), Inches(2.4))
        tf = tb.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = o_title
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = ACCENT
        p.space_after = Pt(8)

        p = tf.add_paragraph()
        p.text = o_desc
        p.font.size = Pt(10.5)
        p.font.color.rgb = TEXT_DARK

    # ==========================================
    # SLIDE 9: Conclusion
    # ==========================================
    s9 = prs.slides.add_slide(blank_layout)
    bg9 = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg9.fill.solid()
    bg9.fill.fore_color.rgb = NAVY
    bg9.line.color.rgb = NAVY

    tb9 = s9.shapes.add_textbox(Inches(1.5), Inches(1.5), Inches(10.333), Inches(4.5))
    tf9 = tb9.text_frame
    tf9.word_wrap = True

    p = tf9.paragraphs[0]
    p.text = "CONCLUSION & SUMMARY"
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = RGBColor(167, 139, 250)

    p = tf9.add_paragraph()
    p.text = "Key Takeaways from the Seminar Study"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.space_after = Pt(20)

    concl_points = [
        "Architectural Diversity: Modern detection offers distinct trade-offs between two-stage accuracy, single-stage efficiency, and transformer global context.",
        "Operational Reality: Benchmark leaderboards do not reflect true surveillance performance where occlusion, compression, and distance degrade features.",
        "Holistic Evaluation: Reliable system design demands multi-metric validation balancing precision, recall, latency (FPS), and edge compute limits.",
        "Responsible Deployment: Future surveillance architectures must blend high-accuracy localization with automated privacy safeguards."
    ]

    for pt in concl_points:
        p = tf9.add_paragraph()
        p.text = "✔  " + pt
        p.font.size = Pt(13)
        p.font.color.rgb = RGBColor(226, 232, 240)
        p.space_after = Pt(10)

    p = tf9.add_paragraph()
    p.text = "\nThank You!  |  Questions & Discussion"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = RGBColor(244, 114, 182)

    prs.save(output_path)
    print(f"Presentation successfully saved to: {output_path}")

if __name__ == "__main__":
    out_dir = r"C:\Users\ADMIN\.gemini\antigravity\scratch\learnahead-platform"
    out_file = os.path.join(out_dir, "AI_Detection_Seminar_Presentation.pptx")
    create_deck(out_file)
