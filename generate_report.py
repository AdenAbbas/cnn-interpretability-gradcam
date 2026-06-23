from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Page margins ──────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin   = Inches(1.2)
    section.right_margin  = Inches(1.2)

# ── Helper functions ──────────────────────────────────────────
def heading(text, level=1):
    p = doc.add_heading(text, level=level)
    p.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    return p

def body(text, space_after=6):
    p = doc.add_paragraph(text)
    p.style = doc.styles['Normal']
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    fmt = p.paragraph_format
    fmt.line_spacing = Pt(13)
    return p

def italic_body(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.italic = True
    p.paragraph_format.space_after = Pt(6)
    return p

FEATURES = r'C:\Users\ROG ZEPHYRUS\OneDrive\Documents\Machile Learning Project\features'
GRAPHS   = r'C:\Users\ROG ZEPHYRUS\OneDrive\Documents\Machile Learning Project\graphs'

def insert_image(path, caption, width_inches=5.5):
    import os
    if os.path.exists(path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after  = Pt(4)
        p.add_run().add_picture(path, width=Inches(width_inches))
    else:
        image_placeholder(caption)
        return
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size   = Pt(9)
    cap.runs[0].font.italic = True
    cap.paragraph_format.space_after = Pt(12)

def image_placeholder(caption):
    """Grey shaded box as image placeholder."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # shade the paragraph
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'D9D9D9')
    pPr.append(shd)
    run = p.add_run(f'\n\n[ INSERT FIGURE: {caption} ]\n\n')
    run.font.size  = Pt(10)
    run.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
    run.font.italic = True
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.space_before = Pt(8)
    # caption line
    cap = doc.add_paragraph(f'Figure: {caption}')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.italic = True
    cap.paragraph_format.space_after = Pt(12)
    return p

def divider():
    p = doc.add_paragraph()
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.space_before = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'BFBFBF')
    pBdr.append(bottom)
    pPr.append(pBdr)

def marks_label(marks):
    p = doc.add_paragraph()
    run = p.add_run(f'({marks} marks)')
    run.font.size  = Pt(9)
    run.font.color.rgb = RGBColor(0x70, 0x70, 0x70)
    run.font.italic = True
    p.paragraph_format.space_after = Pt(4)

# ════════════════════════════════════════════════════════════════
# COVER PAGE
# ════════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(60)
run = p.add_run('UFCEKN-30-3 — Advanced Machine Learning')
run.font.size = Pt(13)
run.font.bold = True
run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Final Project: Read, Implement, Extend')
run.font.size = Pt(11)
run.font.color.rgb = RGBColor(0x40, 0x40, 0x40)

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('P08 — Visualizing and Understanding Convolutional Networks')
run.font.size = Pt(16)
run.font.bold = True

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Zeiler & Fergus (2013)')
run.font.size = Pt(11)
run.font.italic = True

doc.add_paragraph()
doc.add_paragraph()

for label, placeholder in [
    ('Student Number:', '[STUDENT NUMBER]'),
    ('Contribution Route:', 'Route 1 — Methodology Extension'),
    ('Word Count:', '[WORD COUNT — body text only]'),
    ('GitHub:', '[GITHUB LINK]'),
    ('Submission Deadline:', '26 May 2026, 14:00'),
]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b = p.add_run(f'{label} ')
    b.font.bold = True
    b.font.size = Pt(11)
    v = p.add_run(placeholder)
    v.font.size = Pt(11)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════
# ABSTRACT
# ════════════════════════════════════════════════════════════════
heading('Abstract', level=1)
body(
    'Zeiler and Fergus (2013) introduced a deconvolutional network (deconvnet) technique to '
    'visualise the internal feature representations of convolutional neural networks (CNNs), '
    'addressing the fundamental opacity of deep learning models at the time. This work reproduces '
    'the core visualisation experiments using a pretrained VGG16 model as a modern substitute for '
    'the original ZFNet architecture, applying feature map visualisation and occlusion sensitivity '
    'analysis across five ImageNet classes. As the methodology extension, Grad-CAM (Selvaraju et al., '
    '2017) is introduced as a comparative visualisation approach, evaluated against occlusion '
    'sensitivity on 50 images across five classes using Spearman rank correlation. Results show a '
    'mean correlation of r = 0.120, indicating the two methods measure fundamentally different '
    'aspects of network behaviour. Occlusion sensitivity demonstrates superior localisation '
    'precision, while Grad-CAM offers faster computation but inherits model errors under '
    'uncertainty. Neither method is found to be strictly superior, suggesting complementary '
    'deployment depending on use case.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A1
# ════════════════════════════════════════════════════════════════
heading('A1 — Problem Statement & Formulation', level=1)
marks_label('10 marks')

body(
    'By 2013, convolutional neural networks had produced state-of-the-art results on large-scale '
    'image classification benchmarks. AlexNet (Krizhevsky et al., 2012) achieved a top-5 error '
    'rate of 16.4% on ImageNet — nearly half that of the next best entry — yet the mechanisms '
    'responsible for this performance were entirely unknown. No principled method existed for '
    'understanding what features intermediate layers had learned, whether the model was genuinely '
    'localising objects or exploiting background context, or why particular architectural choices '
    'produced better results. This opacity reduced model development to trial and error, which '
    'Zeiler and Fergus (2013) identified as a fundamental barrier to scientific progress in the field.'
)

body(
    'The paper introduces a visualisation technique that maps intermediate feature activations back '
    'to input pixel space using a deconvolutional network (deconvnet). Inputs are RGB images of '
    'size 224x224 pixels, preprocessed through mean subtraction and random cropping. Outputs are '
    'not classification predictions but visual reconstructions — pixel-space projections revealing '
    'which input patterns most strongly activate a given feature map at each layer. A secondary '
    'output is an occlusion sensitivity map, generated by systematically replacing 40x40 pixel '
    'patches of the input with a grey square and recording the resulting drop in classification '
    'confidence across spatial positions.'
)

body(
    'The method assumes a fully trained, discriminatively supervised CNN. The deconvnet is attached '
    'as a diagnostic probe and makes no modifications to the network weights. The core assumption '
    'is that the strongest activations within a feature map correspond to semantically meaningful '
    'input patterns, and that projecting these back to pixel space yields interpretable representations.'
)

body(
    'This problem mattered because without interpretability, improving CNNs required guesswork. '
    'Zeiler and Fergus applied their own visualisations to diagnose aliasing artefacts and filter '
    'dominance problems in AlexNet, leading directly to ZFNet — a modified architecture that '
    'outperformed AlexNet by 1.7% top-5 error on ImageNet.'
)

body(
    'This work extends the original contribution by applying both the deconvnet visualisation and '
    'occlusion sensitivity to a pretrained VGG16, and introducing Grad-CAM as a comparative method. '
    'The contribution evaluates whether gradient-based visualisation offers meaningful improvements '
    'over the original occlusion-based approach in terms of localisation accuracy and reliability '
    'across varied image categories.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A2
# ════════════════════════════════════════════════════════════════
heading('A2 — Literature Review', level=1)
marks_label('20 marks')

heading('Prior Work', level=2)

body(
    'The foundations of CNN visualisation begin with LeCun et al. (1989), who introduced '
    'convolutional networks for handwritten digit recognition. While the architecture established '
    'core principles of local connectivity and weight sharing, it provided no mechanism for '
    'understanding what the learned filters represented, leaving interpretability as an open '
    'problem from the outset.'
)

body(
    'Jarrett et al. (2009) explored multi-stage architectures for object recognition, demonstrating '
    'that rectified linear units and pooling operations improve classification performance but '
    'further obscure internal representations, deepening the interpretability gap. Hinton et al. '
    '(2012) introduced Dropout as a regularisation strategy, improving generalisation but adding '
    'another layer of complexity with no corresponding improvement in model transparency.'
)

body(
    'Erhan et al. (2009) made one of the first direct attempts at CNN visualisation by performing '
    'gradient ascent in image space to find inputs that maximally activate individual units. While '
    'conceptually significant, this approach required careful initialisation, produced unrealistic '
    'images, and gave no information about a unit\'s invariances to natural image transformations — '
    'a limitation Zeiler and Fergus directly cite as motivation for their work.'
)

body(
    'Zeiler et al. (2011) proposed the deconvolutional network architecture that would later form '
    'the backbone of P08. In its original form, the deconvnet was proposed for unsupervised '
    'learning, not visualisation. The 2013 paper repurposed it as a diagnostic tool, a conceptual '
    'shift that enabled the core contribution.'
)

body(
    'Krizhevsky et al. (2012) demonstrated AlexNet\'s record-breaking performance on ImageNet, '
    'establishing the benchmark that Zeiler and Fergus sought to both understand and surpass. '
    'AlexNet\'s success made the interpretability question urgent — a model this powerful with no '
    'explainability was scientifically unsatisfying and practically risky.'
)

heading('Subsequent Work', level=2)

body(
    'Zhou et al. (2016) introduced Class Activation Mapping (CAM), which addressed a key '
    'limitation of the deconvnet approach — the inability to produce smooth, class-discriminative '
    'maps without architectural modification. CAM achieves spatial localisation by modifying the '
    'network to use global average pooling. However, this requires architectural changes to the '
    'network, limiting its applicability to existing trained models.'
)

body(
    'Selvaraju et al. (2017) extended CAM into Grad-CAM, removing the architectural constraint '
    'by using gradients flowing into the final convolutional layer to produce class-discriminative '
    'heatmaps. Grad-CAM works on any CNN without modification and produces visualisations in a '
    'single forward-backward pass — directly addressing the computational cost of occlusion '
    'sensitivity. This paper forms the basis of the methodology extension in this work.'
)

body(
    'Springenberg et al. (2014) proposed Guided Backpropagation, combining gradient signals with '
    'ReLU constraints to produce sharper, higher-resolution visualisations than deconvnet '
    'projections. This work highlighted that the deconvnet\'s use of the rectified gradient was '
    'an arbitrary choice, and that alternative gradient propagation rules could yield cleaner results.'
)

heading('Field Narrative', level=2)

body(
    'Zeiler and Fergus (2013) sits at a pivotal moment in the field — it did not introduce the '
    'CNN, nor did it resolve interpretability, but it opened a distinct line of research into '
    'post-hoc model explanation that continues today through methods including SHAP, LIME, and '
    'attention visualisation in transformers. The paper bridged two previously separate '
    'communities: computer vision performance research and model diagnostics, establishing that '
    'visualisation could be both scientifically informative and practically useful for architecture design.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A3
# ════════════════════════════════════════════════════════════════
heading('A3 — Datasets', level=1)
marks_label('5 marks')

body(
    'Zeiler and Fergus (2013) primarily use the ImageNet Large Scale Visual Recognition Challenge '
    '2012 dataset (Russakovsky et al., 2015), comprising 1.3 million training images and 50,000 '
    'validation images across 1,000 classes. The dataset\'s scale and diversity make it appropriate '
    'for training and evaluating general-purpose visual feature extractors. A known limitation is '
    'its Western and English-language bias in class selection, and its focus on object-centric '
    'images that do not reflect the complexity of real-world scene understanding.'
)

body(
    'The paper additionally evaluates feature generalisation on Caltech-101 (9,144 images, 101 '
    'categories) and Caltech-256 (30,607 images, 256 categories). These datasets are significantly '
    'smaller than ImageNet, limiting their use as standalone training sets but making them '
    'appropriate for transfer learning evaluation. PASCAL VOC 2012 is used for multi-label '
    'classification, though the authors note their single-label model is poorly suited to this task.'
)

body(
    'For this implementation, the ImageNet validation set is streamed via HuggingFace to source '
    '50 images across five classes: Labrador Retriever, Tabby Cat, Sports Car, American Robin, '
    'and Keyboard. This is consistent with the paper\'s use of validation images for all '
    'visualisation experiments, and avoids downloading the full 6.3GB dataset.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A4
# ════════════════════════════════════════════════════════════════
heading('A4 — Research Gaps, Questions & Hypotheses', level=1)
marks_label('15 marks')

heading('Research Gap', level=2)
body(
    'Zeiler and Fergus (2013) established that CNN feature activations could be meaningfully '
    'visualised through deconvnet projections and validated through occlusion sensitivity '
    'experiments. However, the occlusion sensitivity method carries significant practical '
    'limitations the paper does not address. It requires hundreds of forward passes per image, '
    'making it computationally expensive at scale. It produces coarse, blocky heatmaps whose '
    'resolution is constrained by the chosen patch size. Most critically, as demonstrated in this '
    'work, it exhibits a single-focus limitation — it identifies the most critical region for '
    'classification but cannot simultaneously highlight multiple important regions within the same '
    'image. These limitations were not resolved by the original paper and represent a clear gap '
    'in the visualisation methodology.'
)

heading('Research Question', level=2)
body(
    'Does Grad-CAM, a gradient-based visualisation method developed four years after Zeiler and '
    'Fergus (2013), produce more reliable and spatially consistent explanations than occlusion '
    'sensitivity across diverse image categories, and under what conditions do the two methods '
    'agree or diverge?'
)

heading('Hypothesis', level=2)
body(
    'It is hypothesised that Grad-CAM will show moderate positive correlation with occlusion '
    'sensitivity on images where the model is highly confident, as both methods should agree on '
    'the dominant discriminative region. However, on images where the model is uncertain or where '
    'multiple salient objects are present, the correlation will decrease — with Grad-CAM '
    'distributing attention more broadly and occlusion sensitivity remaining focused on a single '
    'region. This hypothesis is grounded in the architectural difference between the methods: '
    'occlusion measures behavioural output changes, while Grad-CAM measures internal gradient '
    'signals that are inherently more sensitive to model confidence.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A5
# ════════════════════════════════════════════════════════════════
heading('A5 — Method & Architecture', level=1)
marks_label('15 marks — Original method: 5 marks | Contribution: 10 marks')

p = doc.add_paragraph()
b = p.add_run('GitHub Repository: ')
b.font.bold = True
v = p.add_run('[INSERT GITHUB LINK]')
v.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)
p.paragraph_format.space_after = Pt(4)

p2 = doc.add_paragraph()
b2 = p2.add_run('Contribution Route: ')
b2.font.bold = True
p2.add_run('Route 1 — Methodology Extension')
p2.paragraph_format.space_after = Pt(8)

heading('Original Method', level=2)

body(
    'Zeiler and Fergus (2013) introduce two core visualisation techniques applied to a trained '
    'CNN. The first is a deconvolutional network (deconvnet), attached as a probe to each layer. '
    'To visualise a given activation, all other activations in that layer are zeroed and the '
    'remaining feature map is passed backwards through the deconvnet via three operations: '
    'unpooling reconstructs spatial locations using switch variables — indices recorded during '
    'the forward pass that identify which pixel within each pooling region held the maximum '
    'value. Rectification applies ReLU to the unpooled signal. Filtering applies the transposed '
    'convolutional weights, each filter flipped horizontally and vertically, projecting '
    'activations back to pixel space.'
)

body(
    'The second technique is occlusion sensitivity: a grey 40×40 pixel patch is '
    'systematically slid across the input image at fixed intervals, and the drop in class '
    'confidence is recorded at each position to produce a spatial heatmap of critical regions.'
)

body(
    'ZFNet is an 8-layer CNN trained on ImageNet 2012 for 70 epochs using SGD, batch size 128, '
    'learning rate 0.01 reduced by a factor of 10 three times during training, and momentum 0.9. '
    'Dropout is applied in fully connected layers. Data augmentation includes random crops and '
    'horizontal flips. The loss function is cross-entropy over 1,000 softmax outputs.'
)

insert_image(FEATURES + r'\download (8).png', 'Figure 1: Architecture Comparison — ZFNet (Zeiler & Fergus, 2013) vs VGG16 (this implementation)', width_inches=6)

body(
    'This implementation uses pretrained VGG16 (Simonyan and Zisserman, 2014) in place of '
    'ZFNet, which is unavailable in standard PyTorch libraries. The paper explicitly states the '
    'deconvnet attaches to any trained convnet, directly justifying this substitution.'
)

heading('Contribution — Grad-CAM Comparison', level=2)

body(
    'Grad-CAM (Selvaraju et al., 2017) is applied to the same VGG16 as a comparative '
    'visualisation method. Grad-CAM computes the gradient of the target class score yᶜ '
    'with respect to feature maps Aᵏ of the final convolutional layer. Each map is '
    'weighted by its global average gradient:'
)

italic_body('αᶜ_k = (1/Z) Σ_ij (∂yᶜ / ∂Aᵏ_ij)')

body('The class-discriminative heatmap is:')

italic_body('Lᶜ = ReLU(Σ_k αᶜ_k · Aᵏ)')

body(
    'ReLU retains only regions with positive influence on the target class. Grad-CAM requires '
    'a single forward-backward pass — orders of magnitude faster than occlusion sensitivity.'
)

body(
    'Grad-CAM is selected because Selvaraju et al. (2017) demonstrate it applies to any CNN '
    'without architectural modification, satisfying the same constraint as occlusion sensitivity. '
    'Both methods operate post-hoc on identical model weights and images with no adaptations '
    'required, making Spearman rank correlation a principled comparison metric. The experimental '
    'setup applies both methods to 50 ImageNet validation images across five classes on the same '
    'pretrained VGG16, ensuring any difference in output reflects the methods themselves rather '
    'than model or data variation.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A6
# ════════════════════════════════════════════════════════════════
heading('A6 — Evaluation Metrics', level=1)
marks_label('5 marks')

body(
    'The primary metric for the contribution evaluation is Spearman rank correlation, which '
    'measures the monotonic relationship between the ranked pixel importance values produced by '
    'occlusion sensitivity and Grad-CAM. Spearman correlation is chosen over Pearson correlation '
    'because the heatmap values are not normally distributed — occlusion maps are coarse and '
    'discrete while Grad-CAM maps are smooth and continuous. Spearman correlation makes no '
    'distributional assumptions and is therefore more appropriate for comparing these '
    'heterogeneous outputs.'
)

body(
    'Correlation is computed per image and averaged per class, producing both a mean and standard '
    'deviation that capture not only the level of agreement but its consistency across images. '
    'A coefficient of r = 1.0 indicates perfect spatial agreement; r = 0.0 indicates no '
    'relationship; negative values indicate systematic disagreement. A limitation of this metric '
    'is that it measures rank agreement rather than magnitude agreement — two maps could have '
    'high correlation while differing substantially in the intensity of their activations.'
)

body(
    'For the original paper reproduction, top-5 prediction confidence is used as a proxy metric, '
    'allowing comparison between VGG16\'s performance and the paper\'s reported ZFNet results. '
    'Confidence drop curves provide a complementary metric, quantifying how much classification '
    'confidence falls as the occlusion patch size increases.'
)
divider()

# ════════════════════════════════════════════════════════════════
# A7
# ════════════════════════════════════════════════════════════════
heading('A7 — Implementation & Results', level=1)
marks_label('30 marks — Original results: 15 marks | Contribution results: 15 marks')

heading('Note on Training', level=2)
body(
    'The original paper trains ZFNet from scratch over 70 epochs across two GTX580 GPUs. This '
    'implementation uses pretrained VGG16 — no training was performed. This is appropriate: the '
    'deconvnet is a post-hoc probe applied to an already-trained model, and the paper explicitly '
    'states it applies to any trained convnet. Confidence drop curves replace training curves as '
    'the dynamic analysis.'
)

heading('Original Paper Results', level=2)

body(
    'VGG16\'s 64 first-layer filters appear as colour gradient patches across a 3×3 receptive '
    'field. ZFNet\'s 7×7 filters produce structured edge detectors and orientation-selective '
    'patterns, as shown in Figure 2 of the paper. The difference is architectural — a 3×3 filter '
    'cannot encode a spatially extended edge. This confirms the paper\'s design decision: ZFNet\'s '
    'larger filters were chosen specifically to produce interpretable first-layer visualisations. '
    'VGG16 trades first-layer interpretability for depth.'
)

insert_image(FEATURES + r'\layer1_filters.png', 'Figure 2: Layer 1 Learned Filters — VGG16 (64 filters, 3×3)', width_inches=5.5)

body(
    'Feature maps across five layers demonstrate the hierarchical abstraction described in the '
    'paper. Layer 1 preserves edges and colour boundaries — the image subject remains '
    'recognisable. By Layer 3, activations respond to surface texture rather than structure. '
    'Layer 5 maps are sparse and high-magnitude, with individual channels firing on semantically '
    'specific regions with no visible correspondence to the input. The sparsity at Layer 5 is '
    'significant: the network has learned highly selective detectors by this depth, consistent '
    'with the paper\'s finding that deeper layers encode class-specific, invariant representations.'
)

insert_image(FEATURES + r'\feature_map_evolution.png', 'Figure 3: Feature Map Evolution Across 5 Layers — Labrador Image', width_inches=6)

insert_image(FEATURES + r'\feature_maps_across_layers.png', 'Figure 4: Feature Maps Across 5 Layers — 8 Channels per Layer', width_inches=6)

body(
    'Occlusion sensitivity applied to a Labrador image (97.66% confidence) correctly localises '
    'the critical region to the dog\'s face — eye and nose area — directly replicating Figure 7 '
    'of the paper. When this region is occluded, confidence drops sharply; covering surrounding '
    'regions leaves confidence near baseline. This validates the paper\'s central claim: the '
    'network uses discriminative image features rather than background context.'
)

insert_image(GRAPHS + r'\occlusion_single.png', 'Figure 5: Occlusion Sensitivity Map — Labrador Retriever (97.66% confidence)', width_inches=5.5)

insert_image(GRAPHS + r'\confidence_drop_curve.png', 'Figure 6: Confidence Drop vs Occlusion Patch Size — All 5 Classes', width_inches=5)

body(
    'The Bird class drops steeply at approximately 80px, consistent with a small localised '
    'subject. The Car class shows a gradual linear drop — the model uses the full vehicle '
    'silhouette. The Keyboard class anomalously rises before falling: covering small regions '
    'reduces keyboard-like features, temporarily increasing abacus confidence.'
)

_tbl = doc.add_table(rows=4, cols=3)
_tbl.style = 'Table Grid'
for i, h in enumerate(['Metric', 'ZFNet (Zeiler & Fergus, 2013)', 'VGG16 (this work)']):
    _c = _tbl.rows[0].cells[i]
    _c.text = h
    _c.paragraphs[0].runs[0].font.bold = True
    _c.paragraphs[0].runs[0].font.size = Pt(10)
for r, _row in enumerate([
    ['Top-5 Error (ImageNet)', '14.8%', '7.3%'],
    ['First-layer interpretability', 'High (7×7 edge detectors)', 'Low (3×3 colour gradients)'],
    ['Occlusion localisation', 'Correct (face region)', 'Correct (face region)'],
]):
    for c, val in enumerate(_row):
        _c = _tbl.rows[r + 1].cells[c]
        _c.text = val
        _c.paragraphs[0].runs[0].font.size = Pt(10)
doc.add_paragraph()

insert_image(GRAPHS + r'\top5_predictions.png', 'Figure 7: Top-5 Predictions per Class — VGG16', width_inches=5.5)

body(
    'VGG16 outperforms ZFNet by 7.5 percentage points on top-5 error, attributable to '
    'architectural depth and three years of advances, not the visualisation methodology. The '
    'more meaningful comparison is qualitative: both models produce occlusion maps that correctly '
    'localise discriminative regions, supporting the paper\'s claim that the technique is '
    'architecture-agnostic.'
)

heading('Contribution Results', level=2)

_tbl2 = doc.add_table(rows=7, cols=4)
_tbl2.style = 'Table Grid'
for i, h in enumerate(['Class', 'Mean r', 'SD', 'Model Confidence']):
    _c = _tbl2.rows[0].cells[i]
    _c.text = h
    _c.paragraphs[0].runs[0].font.bold = True
    _c.paragraphs[0].runs[0].font.size = Pt(10)
for r, _row in enumerate([
    ['Keyboard', '0.270', '0.317', '59.58% (misclassified)'],
    ['Cat', '0.217', '0.140', '50.91%'],
    ['Labrador', '0.141', '0.189', '97.66%'],
    ['Car', '0.036', '0.239', '33.4%'],
    ['Bird', '−0.063', '0.162', 'varied'],
    ['Overall', '0.120', '—', '—'],
]):
    for c, val in enumerate(_row):
        _c = _tbl2.rows[r + 1].cells[c]
        _c.text = val
        _c.paragraphs[0].runs[0].font.size = Pt(10)
        if r == 5:
            _c.paragraphs[0].runs[0].font.bold = True
doc.add_paragraph()

insert_image(GRAPHS + r'\correlation_results.png', 'Figure 8: Mean Spearman Correlation per Class with Error Bars', width_inches=5)

insert_image(GRAPHS + r'\correlation_heatmap.png', 'Figure 9: Per-Image Spearman Correlation Heatmap — All 50 Images', width_inches=5)

insert_image(GRAPHS + r'\per_class_comparison.png', 'Figure 10: Side-by-Side Comparison — Original Image, Occlusion Sensitivity, Grad-CAM (5 classes)', width_inches=6)

insert_image(GRAPHS + r'\occlusion_vs_gradcam_single.png', 'Figure 11: Occlusion Sensitivity vs Grad-CAM — Labrador Retriever', width_inches=5.5)

body(
    'The A4 hypothesis predicted confidence-dependent correlation — higher on confident, '
    'single-object images and lower on uncertain ones. Cat and Labrador show higher correlation '
    'than Car and Bird, consistent with this. However, Keyboard — misclassified at 59.58% '
    'confidence — achieves the highest mean correlation, directly contradicting the prediction. '
    'Keyboard Image 6 reaches r = 0.76. Both methods agree because VGG16\'s error is spatially '
    'coherent: keyboard and abacus share a repeating grid pattern, and both methods identify '
    'that grid as the discriminative region. High correlation reflected agreement on a shared '
    'mistake, not a correct classification. The hypothesis was partially wrong, but the finding '
    'is more informative than confirmation would have been.'
)

body(
    'Overall r = 0.120 is weak — the methods do not substantially agree. The Bird class '
    'produced negative correlations on the majority of images: Grad-CAM activated on background '
    'foliage while occlusion correctly localised the bird. Keyboard\'s SD of 0.317 indicates '
    'results ranging from near-zero to r = 0.76 within the same class — too inconsistent for '
    'strong claims. A deeper limitation: Spearman correlation compares two fundamentally '
    'different distributions — discrete coarse patches versus smooth continuous heatmaps. A '
    'spatial overlap metric on thresholded maps would be more appropriate in future work.'
)

body(
    'Occlusion sensitivity measures behavioural impact; Grad-CAM measures internal gradient '
    'signal. They agree when the discriminative region is singular and the model is confident. '
    'They diverge when the model attends to background features or multiple regions. Neither is '
    'superior — occlusion offers precise localisation, Grad-CAM offers faster holistic diagnosis. '
    'The appropriate choice depends on the task.'
)
divider()

# ════════════════════════════════════════════════════════════════
# REFERENCES
# ════════════════════════════════════════════════════════════════
heading('References', level=1)

# Each ref is a list of (text, italic) tuples
refs = [
    [('Erhan, D., Bengio, Y., Courville, A. and Vincent, P. (2009) Visualizing higher-layer features of a deep network. ', False),
     ('Technical Report', True), (', University of Montreal.', False)],

    [('Hinton, G.E., Srivastava, N., Krizhevsky, A., Sutskever, I. and Salakhutdinov, R.R. (2012) Improving neural networks by preventing co-adaptation of feature detectors. ', False),
     ('arXiv', True), (':1207.0580. Available at: https://arxiv.org/abs/1207.0580 [Accessed 25 May 2026].', False)],

    [('Jarrett, K., Kavukcuoglu, K., Ranzato, M. and LeCun, Y. (2009) What is the best multi-stage architecture for object recognition? ', False),
     ('Proceedings of IEEE International Conference on Computer Vision (ICCV)', True), (', pp. 2146–2153.', False)],

    [('Krizhevsky, A., Sutskever, I. and Hinton, G.E. (2012) ImageNet classification with deep convolutional neural networks. ', False),
     ('Advances in Neural Information Processing Systems', True), (', 25, pp. 1097–1105.', False)],

    [('LeCun, Y., Boser, B., Denker, J.S., Henderson, D., Howard, R.E., Hubbard, W. and Jackel, L.D. (1989) Backpropagation applied to handwritten zip code recognition. ', False),
     ('Neural Computation', True), (', 1(4), pp. 541–551.', False)],

    [('Russakovsky, O., Deng, J., Su, H., Krause, J., Satheesh, S., Ma, S., Huang, Z., Karpathy, A., Khosla, A., Bernstein, M., Berg, A.C. and Fei-Fei, L. (2015) ImageNet large scale visual recognition challenge. ', False),
     ('International Journal of Computer Vision', True), (', 115(3), pp. 211–252.', False)],

    [('Selvaraju, R.R., Cogswell, M., Das, A., Vedantam, R., Parikh, D. and Batra, D. (2017) Grad-CAM: visual explanations from deep networks via gradient-based localization. ', False),
     ('Proceedings of the IEEE International Conference on Computer Vision (ICCV)', True), (', pp. 618–626.', False)],

    [('Simonyan, K. and Zisserman, A. (2014) ', False),
     ('Very deep convolutional networks for large-scale image recognition', True),
     ('. Available at: https://arxiv.org/abs/1409.1556 [Accessed 25 May 2026].', False)],

    [('Springenberg, J.T., Dosovitskiy, A., Brox, T. and Riedmiller, M. (2014) ', False),
     ('Striving for simplicity: the all convolutional net', True),
     ('. Available at: https://arxiv.org/abs/1412.6806 [Accessed 25 May 2026].', False)],

    [('Zeiler, M., Taylor, G. and Fergus, R. (2011) Adaptive deconvolutional networks for mid and high level feature learning. ', False),
     ('Proceedings of IEEE International Conference on Computer Vision (ICCV)', True), (', pp. 2018–2025.', False)],

    [('Zeiler, M.D. and Fergus, R. (2013) ', False),
     ('Visualizing and understanding convolutional networks', True),
     ('. Available at: https://arxiv.org/abs/1311.2901 [Accessed 25 May 2026].', False)],

    [('Zhou, B., Khosla, A., Lapedriza, A., Oliva, A. and Torralba, A. (2016) Learning deep features for discriminative localization. ', False),
     ('Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR)', True), (', pp. 2921–2929.', False)],
]

for ref_parts in refs:
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.left_indent      = Inches(0.4)
    p.paragraph_format.first_line_indent = Inches(-0.4)
    p.paragraph_format.space_after      = Pt(5)
    for text, italic in ref_parts:
        run = p.add_run(text)
        run.font.size   = Pt(10)
        run.font.italic = italic

divider()

# ════════════════════════════════════════════════════════════════
# AI ACKNOWLEDGMENT
# ════════════════════════════════════════════════════════════════
heading('AI Acknowledgment Statement', level=1)
body(
    'This project used Claude (Anthropic) to assist with code implementation, debugging, and '
    'report drafting. All experimental results, figures, and analysis are from the author\'s own '
    'implementation. The author critically engaged with all AI-generated outputs and made '
    'independent judgements throughout.'
)

# ════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════
output_path = r'C:\Users\ROG ZEPHYRUS\OneDrive\Documents\Machile Learning Project\UFCEKN_30_3_FinalProject_[StudentNumber].docx'
doc.save(output_path)
print(f'Saved: {output_path}')
