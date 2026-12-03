import { describe, it, expect } from "vitest";
import { Document, Packer, Paragraph, ParagraphChild, TextRun } from "docx";
import { convertLatexToOmml } from "../src/converters/mathml-to-omml";
import fs from "fs";
import path from "path";

const TEST_EQUATIONS: Array<[string, string, boolean]> = [
  ["Quadratic Formula", String.raw`x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}`, true],
  ["Higher Root", String.raw`\sqrt[3]{x^2 + y^2} + \sqrt[n]{a_1 a_2 \cdots a_n}`, false],
  ["Nested Fraction", String.raw`\frac{1}{1 + \frac{1}{1 + \frac{1}{x}}}`, true],
  ["Summation & Product", String.raw`\sum_{i=1}^{n} i^2 = \prod_{k=1}^{m} \left(1 + \frac{x_k}{k^2}\right)`, true],
  ["Integrals", String.raw`\int_{0}^{\infty} e^{-x^2}\,dx = \frac{\sqrt{\pi}}{2}, \quad \iint_D f(x,y)\,dA`, true],
  ["Limit & Greek", String.raw`\lim_{x \to 0} \frac{\sin(\alpha x)}{\beta x} = \frac{\alpha}{\beta}, \quad \Gamma(\lambda) + \Omega`, true],
  ["Matrix (pmatrix)", String.raw`A = \begin{pmatrix} a_{11} & a_{12} \\ a_{21} & a_{22} \end{pmatrix}`, true],
  ["Determinant (vmatrix)", String.raw`\det(A) = \begin{vmatrix} a & b \\ c & d \end{vmatrix} = ad - bc`, true],
  ["Cases with < and >", String.raw`f(x) = \begin{cases} x^2 & \text{if } x \ge 0 \\ -x & \text{if } x < 0 \end{cases}`, true],
  ["Aligned Equations", String.raw`\begin{aligned} f(x) &= (x+1)^2 \\ &= x^2 + 2x + 1 \end{aligned}`, true],
  ["Accents & Vectors", String.raw`\hat{y} = \vec{w}^\top \mathbf{x} + \bar{\epsilon} + \tilde{f}`, false],
  ["Binomial", String.raw`\binom{n}{k} = \frac{n!}{k!(n-k)!}`, false],
  ["Overbrace & Underbrace", String.raw`\overbrace{a + b + c}^{3\text{ terms}} = \underbrace{x + y}_{z}`, true],
  [
    "Complex Aligned Integrals & Prescript",
    String.raw`\begin{aligned}
\mathcal{F}(x,y,z) &= \lim_{n\to\infty}\left[\sum_{k=1}^n \frac{(-1)^{k+1}}{k^2}\int_0^\pi \frac{x^k\sin^{2k}(\theta)}{1+y^2\cos^2(\theta)}\,d\theta\right] \\
&+ \prod_{j=1}^m \left(\frac{\partial^2}{\partial x^2}+\frac{\partial^2}{\partial y^2}+\frac{\partial^2}{\partial z^2}\right)e^{-(x^2+y^2+z^2)} \\
&= \frac{\Gamma(\alpha+\beta)}{\Gamma(\alpha)\Gamma(\beta)}\cdot {}_2 F_1\left(a,b;c;\frac{x^2}{1+y^2}\right) \\
&+ \oint_{\partial\Omega}(P\,dx+Q\,dy+R\,dz)+\iiint_{\Omega}\nabla\cdot\mathbf{F}\,dV
\end{aligned}`,
    true,
  ],
];

describe("MathML to OMML converter", () => {
  it("converts all equation types to well-formed OMML without raw LaTeX", async () => {
    const paragraphs: Paragraph[] = [];

    for (const [label, latex, display] of TEST_EQUATIONS) {
      const res = convertLatexToOmml(latex, display);
      expect(res, `Failed on ${label}`).not.toBeNull();
      expect(res!.xmlString).toContain("<m:oMath");
      expect(res!.xmlString).not.toContain("\\frac");
      expect(res!.xmlString).not.toContain("\\sqrt");

      if (display) {
        expect(res!.xmlString).toContain("<m:oMathPara");
        paragraphs.push(new Paragraph({ children: [new TextRun({ text: `${label}:`, bold: true })] }));
        paragraphs.push(new Paragraph({ children: [res!.component as unknown as ParagraphChild] }));
      } else {
        paragraphs.push(
          new Paragraph({
            children: [
              new TextRun({ text: `${label}: `, bold: true }),
              res!.component as unknown as ParagraphChild,
            ],
          }),
        );
      }
    }

    // Verify matrix uses stretchy <m:d> and binom uses noBar
    const mat = convertLatexToOmml(String.raw`\begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}`, true);
    expect(mat!.xmlString).toContain("<m:d>");
    expect(mat!.xmlString).toContain('<m:begChr m:val="("/>');
    expect(mat!.xmlString).toContain("<m:m>");

    const binom = convertLatexToOmml(String.raw`\binom{n}{k}`, false);
    expect(binom!.xmlString).toContain('<m:type m:val="noBar"/>');

    const cases = convertLatexToOmml(
      String.raw`\begin{cases} 1 & x < 0 \\ 2 & x \ge 0 \end{cases}`,
      true,
    );
    expect(cases!.xmlString).toContain("&lt;");
    expect(cases!.xmlString).toContain('<m:begChr m:val="{"/>');

    // Verify unbalanced rows in cases/aligned pad <m:mr> to equal <m:e> column counts
    const unbalancedCases = convertLatexToOmml(
      String.raw`f(x) = \begin{cases} 0 \\ 1 & x > 0 \end{cases}`,
      true,
    );
    expect(unbalancedCases).not.toBeNull();
    const mrMatches = unbalancedCases!.xmlString.match(/<m:mr>[\s\S]*?<\/m:mr>/g) ?? [];
    expect(mrMatches).toHaveLength(2);
    expect((mrMatches[0]!.match(/<m:e(?:\s|>|\/)/g) ?? []).length).toBe(2);
    expect((mrMatches[1]!.match(/<m:e(?:\s|>|\/)/g) ?? []).length).toBe(2);

    // Verify no empty <m:e/> in n-ary operators or scripts (eliminates Word dotted boxes)
    const complex = convertLatexToOmml(TEST_EQUATIONS[TEST_EQUATIONS.length - 1][1], true);
    expect(complex).not.toBeNull();
    expect(complex!.xmlString).toContain("<m:sPre>");
    expect(complex!.xmlString).not.toContain("<m:e/></m:nary>");
    expect(complex!.xmlString).not.toContain("<m:e/></m:sSub>");
    expect(complex!.xmlString).not.toContain("<m:e/></m:sSup>");
    expect(complex!.xmlString).not.toContain("<m:e/></m:sPre>");
    // Ensure empty <mspace/> after \Gamma didn't emit a space run
    expect(complex!.xmlString).not.toContain("<m:t xml:space=\"preserve\">Γ</m:t></m:r><m:r><m:rPr><m:nor/></m:rPr><m:t xml:space=\"preserve\"> </m:t>");

    // Verify aligned equations with leading `&` (Eq 5 & Eq 7) have NO empty <m:e/> cells
    const eq5 = convertLatexToOmml(
      String.raw`\begin{aligned} &\frac{\partial^4 u}{\partial t^4} + \alpha\frac{\partial^3 u}{\partial x^2\partial t} \\ &+ \lambda\left(\frac{\partial u}{\partial x}\right)^2 \\ &= \nabla^2 u + F(x,y,z,t) \end{aligned}`,
      true,
    );
    expect(eq5).not.toBeNull();
    expect(eq5!.xmlString).not.toContain("<m:e/>");
    expect(eq5!.xmlString).not.toContain("<m:e></m:e>");

    const eq7 = convertLatexToOmml(
      String.raw`\begin{aligned} \mathcal{Z}(\alpha,\beta,\gamma) &= \lim_{N\to\infty}\sum_{n=1}^{N}\frac{(-1)^n}{n!} \\ &\times \int_0^\infty \frac{x^{n+\alpha-1}e^{-\beta x}}{(1+x^2)^\gamma}\,{}_2 F_1\left(\begin{matrix} n+\alpha,\gamma \\ n+\beta+1 \end{matrix}; -x\right) dx \end{aligned}`,
      true,
    );
    expect(eq7).not.toBeNull();
    expect(eq7!.xmlString).toContain("<m:sPre>");
    expect(eq7!.xmlString).not.toContain("<m:e/>");
    expect(eq7!.xmlString).not.toContain("<m:e></m:e>");

    const doc = new Document({ sections: [{ children: paragraphs }] });
    const buf = await Packer.toBuffer(doc);
    expect(buf.byteLength).toBeGreaterThan(2000);

    const outDir = "C:\\Users\\Admin\\.gemini\\antigravity\\brain\\563a3cc7-1ce2-40ab-90e8-18518abcbab7\\scratch";
    fs.writeFileSync(path.join(outDir, "omml_v2_test.docx"), buf);
  });
});
