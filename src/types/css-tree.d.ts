declare module 'css-tree' {
  export interface CssNode {
    type: string;
    name?: string;
    value?: string;
    prelude?: CssNode | null;
  }

  export interface WalkContext {
    atrule?: { name: string } | null;
  }

  export function parse(source: string, options?: Record<string, unknown>): CssNode;
  export function walk(
    ast: CssNode,
    enter: (this: WalkContext, node: CssNode) => void,
  ): void;
}
