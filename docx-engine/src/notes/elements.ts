// Changed from docx-preview 0.4.1 for OmniDoc; see docx-engine/README.md
import { OpenXmlElementBase, DomType } from "../document/dom";

export abstract class WmlBaseNote implements OpenXmlElementBase {
    type: DomType;
    id: string;
	noteType: string;
    [vw: `vw${string}`]: any;
}

export class WmlFootnote extends WmlBaseNote {
	type = DomType.Footnote
}

export class WmlEndnote extends WmlBaseNote {
	type = DomType.Endnote
}