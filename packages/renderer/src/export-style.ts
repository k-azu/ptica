interface ExternalStyle {
  selector: string;
  properties: { name: string; important: boolean }[];
}

/**
 * Keeps only the rules that match the slide, an element inside it or an ancestor it inherits from. Returns undefined,
 * so that the caller copies every computed property, when a rule cannot be copied as written.
 */
function externalStyles(root: HTMLElement): ExternalStyle[] | undefined {
  const result: ExternalStyle[] = [];
  const seen = new Set<CSSStyleSheet>();
  // Each returns false when a rule cannot be copied as written.
  const sheet = (value: CSSStyleSheet): boolean => {
    if (seen.has(value) || value.disabled) return true;
    seen.add(value);
    return rules(value.cssRules);
  };
  const rules = (values: CSSRuleList): boolean => {
    for (const rule of values) {
      // Animations need their computed values.
      if (rule.type === root.ownerDocument.defaultView!.CSSRule.KEYFRAMES_RULE) return false;
      if ("styleSheet" in rule && rule.styleSheet && !sheet(rule.styleSheet as CSSStyleSheet)) return false;
      if ("selectorText" in rule && "style" in rule) {
        const selector = String(rule.selectorText);
        if (root.closest(selector) || root.querySelector(selector)) {
          const declaration = rule.style as CSSStyleDeclaration;
          const properties = Array.from(declaration, (name) => ({
            name,
            important: declaration.getPropertyPriority(name) === "important",
          }));
          // The all shorthand needs every computed property.
          if (properties.some((prop) => prop.name === "all")) return false;
          result.push({ selector, properties });
        }
      }
      if ("cssRules" in rule && !rules(rule.cssRules as CSSRuleList)) return false;
    }
    return true;
  };
  try {
    const doc = root.ownerDocument;
    return [...doc.styleSheets, ...doc.adoptedStyleSheets].every(sheet) ? result : undefined;
  } catch {
    // Reading the rules of a cross-origin style sheet throws.
    return undefined;
  }
}

/** 接続済みの描画を、ホストのCSSがなくても同じ見た目になるよう固定する。 */
export function freezeExportStyles(root: HTMLElement): SVGStyleElement {
  const doc = root.ownerDocument,
    win = doc.defaultView!;
  let rules = externalStyles(root);
  const inherited = new Set<string>();
  for (let parent = root.parentElement; parent; parent = parent.parentElement) {
    for (const prop of Array.from(parent.style)) inherited.add(prop);
  }
  if (inherited.has("all")) rules = undefined;
  const all = rules ? [] : Array.from(win.getComputedStyle(root)).filter((prop) => !prop.startsWith("--"));
  // インラインの数値は丸め直さない。外部CSSだけを、その要素での計算値にする。
  const styles = [root, ...root.querySelectorAll<HTMLElement>("*")].map((el) => {
    const properties = new Set(el === root ? [...inherited].filter((prop) => !el.style.getPropertyValue(prop)) : []);
    if (rules) {
      for (const rule of rules) {
        const direct = el.matches(rule.selector);
        if ((el === root && root.closest(rule.selector)) || direct) {
          for (const prop of rule.properties) {
            const inline = el.style.getPropertyValue(prop.name);
            if (inline && (!direct || !prop.important || el.style.getPropertyPriority(prop.name) === "important")) continue;
            properties.add(prop.name);
          }
        }
      }
    }
    const computed = win.getComputedStyle(el);
    return { el, values: Array.from(rules ? properties : all, (prop) => [prop, computed.getPropertyValue(prop)] as const) };
  });
  const stylesheet = doc.createElementNS("http://www.w3.org/2000/svg", "style");
  if (rules) {
    for (const { el, values } of styles) for (const [prop, value] of values) el.style.setProperty(prop, value);
    for (const attribute of ["lang", "dir"]) {
      const value = root.closest(`[${attribute}]`)?.getAttribute(attribute);
      if (value !== null && value !== undefined) root.setAttribute(attribute, value);
    }
  } else {
    // 読み取れない外部CSSなどでは、全計算値を固定する従来方式へ戻す。
    const declarations = (values: readonly (readonly [string, string])[]) => values.map(([prop, value]) => `${prop}:${value};`).join("");
    const base = new Map(styles[0]!.values);
    for (const { el, values } of styles) el.style.cssText = declarations(values.filter(([prop, value]) => base.get(prop) !== value));
    root.setAttribute("data-cx-export", "");
    stylesheet.textContent = `[data-cx-export],[data-cx-export] *{${declarations(styles[0]!.values)}}`;
  }
  return stylesheet;
}
