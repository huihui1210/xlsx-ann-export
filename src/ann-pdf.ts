import { renderDocxToVectorPdf } from './vector-pdf';

/**
 * 生成公告 PDF：纯前端矢量渲染。
 * 解析生成的 Word（沿用原 Word 模板版式：页面/文本框/红框/字体/字号/颜色/下划线/行距/缩进/签名图），
 * 用 pdf-lib 直接绘制为矢量文本 PDF（文字可选中、可搜索、可复制），不依赖任何后端或本机安装。
 */
export async function docxBlobToPdf(docxBlob: Blob): Promise<Blob> {
  const bytes = await renderDocxToVectorPdf(docxBlob);
  return new Blob([bytes as unknown as BlobPart], { type: 'application/pdf' });
}
