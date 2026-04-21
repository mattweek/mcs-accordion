import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneButton, PropertyPaneButtonType, PropertyPaneDropdown } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';
import * as $ from 'jquery';
import 'bootstrap';
import styles from './McsAccordionWebPart.module.scss';

import * as strings from 'McsAccordionWebPartStrings';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

export interface IMcsAccordionWebPartProps {
  items: { title: string; content: string }[];
  expandIcon: string;
  contractIcon: string;
  headerColor: string; // New property for header color
  headerBackgroundColor: string; // New property for header background color
  outlineColor: string; // New property for outline color
  headerFontSize: string; // New property for header font size
  headerFontWeight: string; // New property for header font weight
}

export default class McsAccordionWebPart extends BaseClientSideWebPart<IMcsAccordionWebPartProps> {

  public render(): void {
    console.log(styles); // Reference the styles object to avoid the unused variable error

    // Apply dynamic styles
    const root = document.documentElement;
    root.style.setProperty('--header-color', this.properties.headerColor || '#fff');
    root.style.setProperty('--header-background-color', this.properties.headerBackgroundColor || '#00857c');
    root.style.setProperty('--outline-color', this.properties.outlineColor || '#707070');
    root.style.setProperty('--header-font-size', this.properties.headerFontSize || '22px');
    root.style.setProperty('--header-font-weight', this.properties.headerFontWeight || '300');

    let html = `
    <style type="text/css">
      .container-fluid.container-accordions .title-bar {
        background: var(--header-background-color);
        border: solid 1px var(--outline-color);
        align-items: stretch;
        cursor:pointer;
        display: flex;
        justify-content: flex-start;
        margin-top:20px;
      }
      .container-fluid.container-accordions .title-bar .name {
        color: var(--header-color);
        font-size: var(--header-font-size);
        font-weight: var(--header-font-weight);
        flex-grow: 1;
      }
        :root {
    --primary:#0c2340;
    --secondary:#00857c;
    --tertiary:#6eceb2;
    --quarternary:#f7f7f7;

    --accent-1:#bfed33;
    --accent-2:#fff063;
    --accent-3:#69b8f7;
    --accent-4:#688ce8;
    --accent-5:#5450e4;

    --ui-hover:#005c55;
    --ui-text:#757575;
    --ui-divider:#cfd2d7;
    --ui-divider-lite:#e7e8ea;

    --warning:#d52b26;
    --seventy:#707070;
    --eighty:#808080;

    --map-stroke:transparent;
    --map-fill:transparent;

    /*--map-stroke:#c00;
    --map-fill:rgba(255,0,0,0.5);*/
}
	.container-accordions {width:98%}
.container-fluid.container-accordions h2 {
    margin-bottom: 2rem;
}

.container-fluid.container-accordions .accordion-block {
    margin-bottom: 25px;
}
    .container-fluid.container-accordions .title-bar:hover {
    background:var(--ui-hover);
}

.container-fluid.container-accordions .title-bar .the-rest {
    align-items: center;
    display: flex;
    justify-content: flex-start;
    width:100%;
	padding:15px 32px 15px 15px;
}
  .container-fluid.container-accordions .title-bar .accor-ctrl {
    padding:0 30px;
}

.container-fluid.container-accordions .title-bar .accor-ctrl img.selected {
    display:none;
}

.container-fluid.container-accordions .title-bar.selected .accor-ctrl img.default {
    display:none;
}

.container-fluid.container-accordions .title-bar.selected .accor-ctrl img.selected {
    display:block;
}

.container-fluid.container-accordions .accordion-content {
    display:none;
    padding:30px 42px;
}

.container-fluid.container-accordions .accordion-content h3 {
    color:var(--secondary);
    font-size:18px;
    font-weight:400;
    margin:0.5rem 0 1.5rem;
}

.container-fluid.container-accordions .accordion-content h4 {
    color:var(--secondary);
    font-size:16px;
    font-weight:400;
    margin:0.5rem 0 1.5rem;
}
    </style>
    <div class="container-fluid container-standard container-accordions">
      <div class="row">
        <div id="accordionArea" class="col-md-12">`;

    const items = this.properties.items || [];
    items.forEach((item, index) => {
      html += `
        <div class="accordionBlock">
          <div class="title-bar" id="title-${index}">
            <div class="the-rest">
              <div class="name">${escape(item.title)}</div>
              <div class="accor-ctrl">
                <img src="${escape(this.properties.expandIcon)}" class="img-fluid default" alt="">
                <img src="${escape(this.properties.contractIcon)}" class="img-fluid selected">
              </div>
            </div>
          </div>
          <div class="accordion-content" id="content-${index}" style="display: none;">
            ${item.content}
          </div>
        </div>`;
    });

    html += `</div></div></div>`;
    this.domElement.innerHTML = html;
    this.attachEvents();
  }

  private attachEvents(): void {
    $(".title-bar").click(function () {
      $(this).toggleClass("selected");
      $(this).siblings(".accordion-content").slideToggle();
    });
  }

  protected onInit(): Promise<void> {
    // Initialize items with a default value if undefined
    if (!this.properties.items) {
      this.properties.items = [];
    }
    return this._getEnvironmentMessage().then(message => {
      
    });
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const colorChoices = [
      { key: '#0c2340', text: 'Dark blue' },
      { key: '#00857c', text: 'Dark teal' },
      { key: '#6eceb2', text: 'Light teal' },
      { key: '#f7f7f7', text: 'Light grey' },
      { key: '#707070', text: 'Dark grey' },
      { key: '#bfed33', text: 'Yellow' },
      { key: '#ffffff', text: 'White' }
    ];

    return {
      pages: [
        {
          header: { description: "Configure Accordion" },
          groups: [
            {
              groupName: "Accordion Items",
              groupFields: [
                PropertyPaneButton('addItem', {
                  text: "Add Item",
                  buttonType: PropertyPaneButtonType.Primary,
                  onClick: () => this.addItem()
                }),
                ...(this.properties.items || []).map((item, index) => [
                  PropertyPaneTextField(`items[${index}].title`, {
                    label: `Accordion Name ${index + 1}`
                  }),
                  PropertyPaneTextField(`items[${index}].content`, {
                    label: `Accordion Content ${index + 1}`,
                    multiline: true
                  }),
                  PropertyPaneButton(`deleteItem${index}`, {
                    text: "Delete Item",
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: () => this.deleteItem(index)
                  })
                ]).reduce((acc, val) => acc.concat(val), [])
              ]
            },
            {
              groupName: "Styling",
              groupFields: [
                PropertyPaneTextField("expandIcon", {
                  label: "Expand Icon URL"
                }),
                PropertyPaneTextField("contractIcon", {
                  label: "Contract Icon URL"
                }),
                PropertyPaneTextField("headerFontSize", {
                  label: "Header font size",
                  value: this.properties.headerFontSize || "22px"
                }),
                PropertyPaneTextField("headerFontWeight", {
                  label: "Header font weight",
                  value: this.properties.headerFontWeight || "300"
                }),
                PropertyPaneDropdown('headerColor', {
                  label: "Header color",
                  options: colorChoices,
                  selectedKey: this.properties.headerColor
                }),
                PropertyPaneDropdown('headerBackgroundColor', {
                  label: "Header background color",
                  options: colorChoices,
                  selectedKey: this.properties.headerBackgroundColor
                }),
                PropertyPaneDropdown('outlineColor', {
                  label: "Outline color",
                  options: colorChoices,
                  selectedKey: this.properties.outlineColor
                })
              ]
            }
          ]
        }
      ]
    };
  }

  private addItem(): void {
    this.properties.items.push({ title: "", content: "" });
    this.context.propertyPane.refresh();
    this.render();
  }
  
  private deleteItem(index: number): void {
    this.properties.items.splice(index, 1);
    this.context.propertyPane.refresh();
    this.render();
  }
}
