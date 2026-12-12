import { Component } from '@angular/core';
import {
  BuiltInStyle, BorderStyle, Color,
  HorizontalOrigin, ParagraphAlignment, WordDocument,
  ParagraphStyle, TextWrappingStyle, VerticalOrigin, 
} from '@syncfusion/ej2-docx';

@Component({
  selector: 'app-root',
  styleUrl: './app.css',
  templateUrl: './app.html',
})
export class App {

  /** Fetch a sample image as raw bytes for embedding into the document. */
  async fetchImageBytes(path: string): Promise<Uint8Array> {
    const response = await fetch(path);
    if (!response.ok) {
      throw new Error(`Failed to load ${path}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
  }

  async createWord(): Promise<void> {

    // Load the picture bytes first, so the document is only built when the
    // images are guaranteed to be available.
    const mountain200: Uint8Array = await this.fetchImageBytes("assets/Mountain-200.png");
    const mountain300: Uint8Array = await this.fetchImageBytes("assets/Mountain-300.png");

    // Create wordDocument
    let wordDocument = WordDocument.create();

    // Add section
    let section = wordDocument.sections[0];

    // Page setup
    section.pageSetup.margins.all = 74;
    section.pageSetup.pageSize.width = 614;
    section.pageSetup.pageSize.height = 794;

    // Normal style
    let style = wordDocument.styles.getStyle('Normal') as ParagraphStyle;
    style.characterFormat.fontName = 'Calibri';
    style.characterFormat.fontSize = 11;
    style.paragraphFormat.beforeSpacing = 2;
    style.paragraphFormat.afterSpacing = 10;
    style.paragraphFormat.lineSpacing = 13.8;

    // Title
    let paragraph = section.body.paragraphs[0];
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;

    // Heading 1 style
    style = wordDocument.styles.getStyle('Heading1') as ParagraphStyle;
    style.characterFormat.fontName = 'Calibri Light';
    style.characterFormat.fontSize = 16;
    style.characterFormat.textColor = Color.RoyalBlue;
    style.paragraphFormat.beforeSpacing = 12;
    style.paragraphFormat.afterSpacing = 10;
    style.paragraphFormat.keepLines = true;
    style.paragraphFormat.keepFollow = true;
    style.paragraphFormat.outlineLevel = 1;

    let textRange = paragraph.appendText('Adventure Works Cycles');
    textRange.characterFormat.fontSize = 18;
    textRange.characterFormat.fontName = 'Calibri';

    // Description paragraph 1
    paragraph = section.body.appendParagraph();
    paragraph.paragraphFormat.firstLineIndent = 38;
    paragraph.breakCharacterFormat.fontSize = 12;

    textRange = paragraph.appendText('Adventure Works Cycles, the fictitious company on which the AdventureWorks sample databases are based, is a large, multinational manufacturing company. The company manufactures and sells metal and composite bicycles to North American, European and Asian commercial markets. While its base operation is in Bothell, Washington with 290 employees, several regional sales teams are located throughout their market base.');

    textRange.characterFormat.fontSize = 12;

    // Description paragraph 2
    paragraph = section.body.appendParagraph();
    paragraph.paragraphFormat.firstLineIndent = 38;
    paragraph.breakCharacterFormat.fontSize = 12;

    textRange = paragraph.appendText('In 2000, AdventureWorks Cycles bought a small manufacturing plant, Importadores Neptuno, located in Mexico. Importadores Neptuno manufactures several critical subcomponents for the AdventureWorks Cycles product line. These subcomponents are shipped to the Bothell location for final product assembly. In 2001, Importadores Neptuno became the sole manufacturer and distributor of the touring bicycle product group.');

    textRange.characterFormat.fontSize = 12;

    // Product Overview heading
    paragraph = section.body.appendParagraph();
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.horizontalAlignment = ParagraphAlignment.Left;

    textRange = paragraph.appendText('Product Overview');
    textRange.characterFormat.fontSize = 16;
    textRange.characterFormat.fontName = 'Calibri';

    // Table
    let table = section.body.appendTable();
    table.resetCells(2, 2);
    table.tableFormat.borders.borderType = BorderStyle.None;
    table.tableFormat.isAutoResized = true;

    // Row 1 Column 1 - Image
    paragraph = table.rows[0].cells[0].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.breakCharacterFormat.fontSize = 12;

    let picture = paragraph.appendImage(mountain200, { width: 150, height: 100 });

    picture.textWrappingStyle = TextWrappingStyle.TopAndBottom;
    picture.verticalOrigin = VerticalOrigin.Paragraph;
    picture.verticalPosition = 4.5;
    picture.horizontalOrigin = HorizontalOrigin.Column;
    picture.horizontalPosition = -2.15;

    // Row 1 Column 2
    paragraph = table.rows[0].cells[1].appendParagraph();
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.appendText('Mountain-200');

    paragraph = table.rows[0].cells[1].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Product No: BK-M68B-38');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[0].cells[1].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Size: 38');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[0].cells[1].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Weight: 25');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[0].cells[1].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Price: $2,294.99');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    // Row 2 Column 1
    paragraph = table.rows[1].cells[0].appendParagraph();
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.appendText('Mountain-300');

    paragraph = table.rows[1].cells[0].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Product No: BK-M47B-38');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[1].cells[0].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Size: 35');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[1].cells[0].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Weight: 22');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    paragraph = table.rows[1].cells[0].appendParagraph();
    paragraph.paragraphFormat.afterSpacing = 0;
    paragraph.paragraphFormat.lineSpacing = 12;
    paragraph.breakCharacterFormat.fontSize = 12;
    paragraph.breakCharacterFormat.fontName = 'Times New Roman';

    textRange = paragraph.appendText('Price: $1,079.99');
    textRange.characterFormat.fontSize = 12;
    textRange.characterFormat.fontName = 'Times New Roman';

    // Row 2 Column 2 - Image
    paragraph = table.rows[1].cells[1].appendParagraph();
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.lineSpacing = 12;

    picture = paragraph.appendImage(mountain300, { width: 150, height: 100 });

    // Set image position
    picture.textWrappingStyle = TextWrappingStyle.TopAndBottom;
    picture.verticalOrigin = VerticalOrigin.Paragraph;
    picture.verticalPosition = 8.2;
    picture.horizontalOrigin = HorizontalOrigin.Column;
    picture.horizontalPosition = -14.95;

    // Saves the document
    wordDocument.save('Output.docx');
  }
}