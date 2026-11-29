import { describe, expect, it } from "vitest";
import { type Child, Fragment, createRef, h, normalize } from "./index.js";

function Card(props: { title: string; value: string }): Child {
  return (
    <box fill="white" line="1px solid slate-200" padding={16} name={`card-${props.title}`}>
      <column gap={8}>
        <text style="font: 600 14px; color: slate-500">{props.title}</text>
        <text style="font: 700 32px">{props.value}</text>
      </column>
    </box>
  );
}

describe("JSX runtime", () => {
  it("builds plain objects and expands components eagerly", () => {
    const tree = (
      <row gap={24}>
        <Card title="Revenue" value="$87M" />
        <>
          <Card title="Growth" value="18%" />
          {false}
          {null}
        </>
      </row>
    );
    expect(tree.type).toBe("row");
    expect(tree.children).toHaveLength(2);
    const card = tree.children[0];
    expect(typeof card === "object" && card.type).toBe("box");
    expect(JSON.parse(JSON.stringify(tree)).children[1].props.name).toBe("card-Growth");
  });

  it("offers a plain-function form", () => {
    const tree = h("column", { gap: 16 }, h("text", null, "Hello"), [h("spacer", null)]);
    expect(tree).toEqual({
      type: "column",
      props: { gap: 16 },
      children: [
        { type: "text", props: {}, children: ["Hello"] },
        { type: "spacer", props: {}, children: [] },
      ],
    });
  });

  it("expands components and fragments in h()", () => {
    const Card = (p: { title: string; children?: unknown }) =>
      h("box", { padding: 8 }, h("text", null, p.title), p.children as never);
    const tree = h(Card, { title: "Revenue" }, h("text", null, "$87M")) as {
      type: string;
      children: Array<{ type: string }>;
    };
    expect(tree.type).toBe("box");
    expect(tree.children.map((c) => c.type)).toEqual(["text", "text"]);
    expect(h(Fragment, null, h("text", null, "a"), h("text", null, "b"))).toHaveLength(2);
  });
});

describe("normalize", () => {
  it("validates props and records paths", () => {
    const ref = createRef();
    const node = normalize(
      <column name="content">
        <text name="title" ref={ref}>
          Q3 <run bold>review</run>
        </text>
        Bare text becomes a text box
      </column>,
    );
    expect(node.path).toBe("column:content");
    const [title, bare] = node.children;
    expect(typeof title === "object" && title.path).toBe("column:content/text[0]:title");
    expect(typeof bare === "object" && bare.type).toBe("text");
  });

  const message = (tree: unknown) => {
    try {
      normalize(tree);
    } catch (e) {
      return (e as Error).message;
    }
    return "";
  };

  it("explains unknown elements and props with suggestions", () => {
    expect(message(h("column", null, { type: "txt", props: {}, children: [] } as never))).toMatch(
      /unknown element <txt>.*Did you mean "text"/,
    );
    expect(
      message(
        // @ts-expect-error: unknown prop on purpose
        <column justifyContent="middle" />,
      ),
    ).toMatch(/unknown option "justifyContent"\. Did you mean "justify"\?/);
    expect(
      message(
        // @ts-expect-error: unknown prop on purpose
        <row direction="column" />,
      ),
    ).toMatch(/Use <row> or <column>/);
    expect(
      message(
        // @ts-expect-error: unknown prop on purpose
        <box fil="white" />,
      ),
    ).toMatch(/Did you mean "fill"/);
    expect(message(<column gap={-4} />)).toMatch(/gap/);
    expect(message(<grid columns={[]} />)).toMatch(/columns/);
    expect(
      message(
        // @ts-expect-error: unknown chart type on purpose
        <chart type="pie3d" series={[]} />,
      ),
    ).toMatch(/"pie3d" is not one of/);
    expect(message(h("column", null, h("text", { width: "half" } as never, "x")))).toMatch(
      /column\/text\[0\]/,
    );
  });

  it("checks what each element may contain", () => {
    expect(message({ type: "image", props: { source: "a.png" }, children: [h("text", null, "x")] })).toMatch(
      /<image> at image takes no children/,
    );
    expect(
      message(
        <text>
          <row />
        </text>,
      ),
    ).toMatch(/can hold text, <paragraph>, <run> and <br>, not <row>/);
    expect(
      message(
        <column>
          <run>x</run>
        </column>,
      ),
    ).toMatch(/must be inside <text> or <paragraph>/);
    expect(
      message(
        <paragraph>
          <paragraph>x</paragraph>
        </paragraph>,
      ),
    ).toMatch(/can hold text, <run> and <br>/);
  });
});
