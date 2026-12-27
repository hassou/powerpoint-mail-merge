/* global Blob, FormData, fetch */
export interface IPdfGenerationService {
  generatePdf(presentation: Blob, fileName: string): Promise<Blob>;
}

export class HttpPdfGenerationService implements IPdfGenerationService {
  constructor(private readonly serviceUrl: string) {}

  async generatePdf(presentation: Blob, fileName: string): Promise<Blob> {
    const url = this.serviceUrl.trim().replace(/\/$/, "");
    if (!url.startsWith("https://")) {
      throw new Error(
        "The PDF service must use HTTPS. Configure the local PowerPoint PDF service first."
      );
    }
    const body = new FormData();
    body.append("presentation", presentation, `${fileName}.pptx`);
    const response = await fetch(`${url}/api/pdf`, { method: "POST", body });
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(detail || `The PDF service returned status ${response.status}.`);
    }
    const pdf = await response.blob();
    if (pdf.type !== "application/pdf" && pdf.size < 5) {
      throw new Error("The PDF service returned an invalid file.");
    }
    return pdf;
  }
}
