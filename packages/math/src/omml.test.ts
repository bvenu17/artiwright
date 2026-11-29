import { describe, expect, it } from "vitest";
import { latexToMathml } from "./index.js";
import { mathmlToOmml, mathmlToText } from "./omml.js";

const omml = (tex: string) => mathmlToOmml(latexToMathml(tex));

describe("LaTeX to OMML", () => {
  it("builds fractions, roots and scripts", () => {
    const x = omml(String.raw`x = \frac{-b \pm \sqrt{b^2-4ac}}{2a}`);
    expect(x).toContain("<m:f><m:num>");
    expect(x).toContain('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>');
    expect(x).toContain("<m:sSup><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sup>");
  });

  it("gives n-ary operators their limits and operand", () => {
    const sum = omml(String.raw`\sum_{i=1}^{n} x_i`);
    expect(sum).toMatch(/^<m:nary><m:naryPr><m:chr m:val="∑"\/><m:limLoc m:val="undOvr"\/><\/m:naryPr>/);
    // The operand is inside the n-ary, not an empty box beside it.
    expect(sum).toContain("<m:e><m:sSub><m:e><m:r><m:t>x</m:t>");
    expect(omml(String.raw`\int_0^1 f(x)\,dx`)).toContain('<m:limLoc m:val="subSup"/>');
  });

  it("builds brackets, matrices, accents and limits", () => {
    expect(omml(String.raw`\begin{pmatrix} a & b \\ c & d \end{pmatrix}`)).toMatch(
      /<m:d><m:dPr><\/m:dPr><m:e><m:m><m:mr><m:e>.*<\/m:mr><m:mr>/,
    );
    expect(omml(String.raw`\left[ x \right]`)).toContain('<m:begChr m:val="["/><m:endChr m:val="]"/>');
    expect(omml(String.raw`\hat{y}`)).toContain('<m:acc><m:accPr><m:chr m:val="̂"/>');
    expect(omml(String.raw`\bar{x}`)).toMatch(/<m:(acc|bar)>/);
    expect(omml(String.raw`\lim_{n \to \infty} a_n`)).toContain("<m:limLow>");
  });

  it("writes names upright and variables italic, and a plain-text form", () => {
    expect(omml(String.raw`\sin x`)).toContain('<m:rPr><m:sty m:val="p"/></m:rPr><m:t>sin</m:t>');
    expect(mathmlToText(latexToMathml(String.raw`\frac{a+b}{2}`))).toBe("(a + b)/2");
  });

  it("explains TeX it cannot read", () => {
    expect(() => latexToMathml(String.raw`\frac{1}{`)).toThrow(/cannot read the LaTeX/);
  });
});
