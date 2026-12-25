import * as React from "react";
import { BlockNode, InlineNode, parseMarkdown } from "./markdownParser";

function renderInline(nodes: InlineNode[], keyPrefix: string): React.ReactNode[] {
  return nodes.map((node, idx) => {
    const key = `${keyPrefix}-${idx}`;
    switch (node.type) {
      case "text":
        return <React.Fragment key={key}>{node.text}</React.Fragment>;
      case "code":
        return (
          <code key={key} className="md-inline-code">
            {node.text}
          </code>
        );
      case "bold":
        return <strong key={key}>{renderInline(node.children, key)}</strong>;
      case "italic":
        return <em key={key}>{renderInline(node.children, key)}</em>;
      case "strike":
        return <del key={key}>{renderInline(node.children, key)}</del>;
      case "link":
        return (
          <a key={key} href={node.href} target="_blank" rel="noopener noreferrer">
            {renderInline(node.label, key)}
          </a>
        );
      case "break":
        return <br key={key} />;
    }
  });
}

function renderBlocks(blocks: BlockNode[], keyPrefix: string): React.ReactNode[] {
  return blocks.map((block, idx) => {
    const key = `${keyPrefix}-${idx}`;
    switch (block.type) {
      case "heading": {
        const Tag = `h${block.level}` as keyof JSX.IntrinsicElements;
        return <Tag key={key}>{renderInline(block.children, key)}</Tag>;
      }
      case "paragraph":
        return <p key={key}>{renderInline(block.children, key)}</p>;
      case "code":
        return (
          <pre key={key} className="md-code-block">
            {block.lang && <div className="md-code-lang">{block.lang}</div>}
            <code>{block.code}</code>
          </pre>
        );
      case "blockquote":
        return <blockquote key={key}>{renderBlocks(block.children, key)}</blockquote>;
      case "list": {
        const ListTag = block.ordered ? "ol" : "ul";
        return (
          <ListTag key={key}>
            {block.items.map((item, j) => (
              <li key={`${key}-li-${j}`}>{renderInline(item, `${key}-li-${j}`)}</li>
            ))}
          </ListTag>
        );
      }
      case "table":
        return (
          <div key={key} className="md-table-wrap">
            <table>
              <thead>
                <tr>
                  {block.headers.map((cell, c) => (
                    <th key={`${key}-h-${c}`} style={block.alignments[c] ? { textAlign: block.alignments[c]! } : undefined}>
                      {renderInline(cell, `${key}-h-${c}`)}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {block.rows.map((row, r) => (
                  <tr key={`${key}-r-${r}`}>
                    {row.map((cell, c) => (
                      <td key={`${key}-r-${r}-c-${c}`} style={block.alignments[c] ? { textAlign: block.alignments[c]! } : undefined}>
                        {renderInline(cell, `${key}-r-${r}-c-${c}`)}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      case "hr":
        return <hr key={key} />;
    }
  });
}

export const MarkdownContent: React.FC<{ text: string }> = React.memo(({ text }) => {
  const blocks = React.useMemo(() => parseMarkdown(text), [text]);
  return <>{renderBlocks(blocks, "md")}</>;
});
