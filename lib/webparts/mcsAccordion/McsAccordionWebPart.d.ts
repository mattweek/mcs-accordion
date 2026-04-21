import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import 'bootstrap';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
export interface IMcsAccordionWebPartProps {
    items: {
        title: string;
        content: string;
    }[];
    expandIcon: string;
    contractIcon: string;
    headerColor: string;
    headerBackgroundColor: string;
    outlineColor: string;
    headerFontSize: string;
    headerFontWeight: string;
}
export default class McsAccordionWebPart extends BaseClientSideWebPart<IMcsAccordionWebPartProps> {
    render(): void;
    private attachEvents;
    protected onInit(): Promise<void>;
    private _getEnvironmentMessage;
    protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void;
    protected get dataVersion(): Version;
    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration;
    private addItem;
    private deleteItem;
}
//# sourceMappingURL=McsAccordionWebPart.d.ts.map