# Point-by-Point Response to Reviewers

**Manuscript ID**: `ICML-2026-4812`  
**Source Manuscript**: `sample_paper_revised.docx`  
**Summary**: 4 Reviewer Comment(s) — **3 Resolved (✓)**, **1 Open (○)**

We sincerely thank the editor and reviewers for their constructive comments and suggestions. Below we provide a point-by-point response to each comment, along with the exact revised excerpts highlighted in the updated manuscript.

---

## Responses to Reviewer #1

### Comment 1.1 [Resolved ✓] (`para_id: 21B00001`)

> Please state the exact asymptotic complexity bound here instead of calling it generic sparse attention.

**Author Response:**

Thank you for pointing this out. We have updated Section 1 to explicitly state the O(N log N) block-sparse linear attention bound and proved it in Appendix A.

**Revised Manuscript Excerpt (Paragraph 2):**
> 1. Methodology: Our proposed **O(N log N) block-sparse attention** reduces peak memory consumption on 128K-token sequences while maintaining high recall.

---

### Comment 1.2 [Resolved ✓] (`para_id: 21B00002`)

> Clarify that Figure 2 depicts the two-stage block routing topology rather than a generic flow diagram.

**Author Response:**

Clarified! We revised the prose preceding the cross-reference to explicitly specify the two-stage block routing topology while keeping the native Word REF field intact.

**Revised Manuscript Excerpt (Paragraph 3):**
> 2. Routing Architecture: The **two-stage block routing topology is illustrated in Figure 2** alongside kernel latency benchmarks.

---

## Responses to Advisor (Prof. Lin)

### Comment 2.1 [Resolved ✓] (`para_id: 21B00003`)

> 建议补充具体窗口长度（128K context window），并将批注高亮锚定到完整修订短语上。

**Author Response:**

已按建议补充 128K context window 定量指标，并将高亮范围精确对齐至修订后的完整术语短语。

**Revised Manuscript Excerpt (Paragraph 4):**
> 3. Multilingual Evaluation: 实验结果表明，该模块在长文档**128K 上下文窗口 (128K context window)**扩展场景下显著降低了显存开销。

---

## Responses to Reviewer #2

### Comment 3.1 [Open / Pending ○] (`para_id: 21B00004`)

> Could you also evaluate zero-warmup convergence on 256K-token genomics sequences in the camera-ready version?

**Author Response:**

Great suggestion! Preliminary 128K zero-warmup runs already converge within 1.2% perplexity.
We are currently running the full 256K genomics benchmark cluster job and are keeping this thread marked Open until Table 4 is finalized for the camera-ready version.

**Revised Manuscript Excerpt (Paragraph 5):**
> 4. Ablation Study: Across five scientific benchmarks, **sliding-window warmup** stabilizes early gradient norms.

---
