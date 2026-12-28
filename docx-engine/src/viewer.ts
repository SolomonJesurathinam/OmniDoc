import { OpenXmlElement } from './document/dom';
import { DocumentParser } from './document-parser';
import type { HtmlRenderer } from './html-renderer';

/*
 * What the viewer around the engine does for it: the parts too big, or too shared with the other
 * formats, to live in here. All are optional, and without one the engine does as docx-preview did.
 */
export interface Viewer {
	/* The newer copy of a drawing Word wrote beside an older one, where it can be drawn */
	chooseDrawing?(alternate: Element): Element | null;
	/* A drawing, and a shape of Word before 2007, or null for one to read as docx-preview does */
	readDrawing?(parser: DocumentParser, el: Element): OpenXmlElement | null;
	readShape?(parser: DocumentParser, el: Element): OpenXmlElement | null;
	/* An equation, kept on its element for drawMath */
	readMath?(el: Element): any;

	/* Called with each new renderer before it draws, to add what is the viewer's own to its methods */
	prepare?(renderer: HtmlRenderer): void;
	/* The height of a line of a font, as a share of its size, by a font-family value */
	lineFactor?(family: string): string;
}

/* [read], or null with a word in the console where it fails: one bad drawing must not close a file */
export function attempt<T>(what: string, read: () => T): T | null {
	try {
		return read() ?? null;
	} catch (e) {
		console.warn(`docx-engine: ${what}`, e);
		return null;
	}
}
