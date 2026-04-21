var __extends = (this && this.__extends) || (function () {
    var extendStatics = function (d, b) {
        extendStatics = Object.setPrototypeOf ||
            ({ __proto__: [] } instanceof Array && function (d, b) { d.__proto__ = b; }) ||
            function (d, b) { for (var p in b) if (Object.prototype.hasOwnProperty.call(b, p)) d[p] = b[p]; };
        return extendStatics(d, b);
    };
    return function (d, b) {
        if (typeof b !== "function" && b !== null)
            throw new TypeError("Class extends value " + String(b) + " is not a constructor or null");
        extendStatics(d, b);
        function __() { this.constructor = d; }
        d.prototype = b === null ? Object.create(b) : (__.prototype = b.prototype, new __());
    };
})();
var __spreadArray = (this && this.__spreadArray) || function (to, from, pack) {
    if (pack || arguments.length === 2) for (var i = 0, l = from.length, ar; i < l; i++) {
        if (ar || !(i in from)) {
            if (!ar) ar = Array.prototype.slice.call(from, 0, i);
            ar[i] = from[i];
        }
    }
    return to.concat(ar || Array.prototype.slice.call(from));
};
import { Version } from '@microsoft/sp-core-library';
import { PropertyPaneTextField, PropertyPaneButton, PropertyPaneButtonType, PropertyPaneDropdown } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';
import * as $ from 'jquery';
import 'bootstrap';
import styles from './McsAccordionWebPart.module.scss';
import * as strings from 'McsAccordionWebPartStrings';
var McsAccordionWebPart = /** @class */ (function (_super) {
    __extends(McsAccordionWebPart, _super);
    function McsAccordionWebPart() {
        return _super !== null && _super.apply(this, arguments) || this;
    }
    McsAccordionWebPart.prototype.render = function () {
        var _this = this;
        console.log(styles); // Reference the styles object to avoid the unused variable error
        // Apply dynamic styles
        var root = document.documentElement;
        root.style.setProperty('--header-color', this.properties.headerColor || '#fff');
        root.style.setProperty('--header-background-color', this.properties.headerBackgroundColor || '#00857c');
        root.style.setProperty('--outline-color', this.properties.outlineColor || '#707070');
        root.style.setProperty('--header-font-size', this.properties.headerFontSize || '22px');
        root.style.setProperty('--header-font-weight', this.properties.headerFontWeight || '300');
        var html = "\n    <style type=\"text/css\">\n      .container-fluid.container-accordions .title-bar {\n        background: var(--header-background-color);\n        border: solid 1px var(--outline-color);\n        align-items: stretch;\n        cursor:pointer;\n        display: flex;\n        justify-content: flex-start;\n        margin-top:20px;\n      }\n      .container-fluid.container-accordions .title-bar .name {\n        color: var(--header-color);\n        font-size: var(--header-font-size);\n        font-weight: var(--header-font-weight);\n        flex-grow: 1;\n      }\n        :root {\n    --primary:#0c2340;\n    --secondary:#00857c;\n    --tertiary:#6eceb2;\n    --quarternary:#f7f7f7;\n\n    --accent-1:#bfed33;\n    --accent-2:#fff063;\n    --accent-3:#69b8f7;\n    --accent-4:#688ce8;\n    --accent-5:#5450e4;\n\n    --ui-hover:#005c55;\n    --ui-text:#757575;\n    --ui-divider:#cfd2d7;\n    --ui-divider-lite:#e7e8ea;\n\n    --warning:#d52b26;\n    --seventy:#707070;\n    --eighty:#808080;\n\n    --map-stroke:transparent;\n    --map-fill:transparent;\n\n    /*--map-stroke:#c00;\n    --map-fill:rgba(255,0,0,0.5);*/\n}\n\t.container-accordions {width:98%}\n.container-fluid.container-accordions h2 {\n    margin-bottom: 2rem;\n}\n\n.container-fluid.container-accordions .accordion-block {\n    margin-bottom: 25px;\n}\n    .container-fluid.container-accordions .title-bar:hover {\n    background:var(--ui-hover);\n}\n\n.container-fluid.container-accordions .title-bar .the-rest {\n    align-items: center;\n    display: flex;\n    justify-content: flex-start;\n    width:100%;\n\tpadding:15px 32px 15px 15px;\n}\n  .container-fluid.container-accordions .title-bar .accor-ctrl {\n    padding:0 30px;\n}\n\n.container-fluid.container-accordions .title-bar .accor-ctrl img.selected {\n    display:none;\n}\n\n.container-fluid.container-accordions .title-bar.selected .accor-ctrl img.default {\n    display:none;\n}\n\n.container-fluid.container-accordions .title-bar.selected .accor-ctrl img.selected {\n    display:block;\n}\n\n.container-fluid.container-accordions .accordion-content {\n    display:none;\n    padding:30px 42px;\n}\n\n.container-fluid.container-accordions .accordion-content h3 {\n    color:var(--secondary);\n    font-size:18px;\n    font-weight:400;\n    margin:0.5rem 0 1.5rem;\n}\n\n.container-fluid.container-accordions .accordion-content h4 {\n    color:var(--secondary);\n    font-size:16px;\n    font-weight:400;\n    margin:0.5rem 0 1.5rem;\n}\n    </style>\n    <div class=\"container-fluid container-standard container-accordions\">\n      <div class=\"row\">\n        <div id=\"accordionArea\" class=\"col-md-12\">";
        var items = this.properties.items || [];
        items.forEach(function (item, index) {
            html += "\n        <div class=\"accordionBlock\">\n          <div class=\"title-bar\" id=\"title-".concat(index, "\">\n            <div class=\"the-rest\">\n              <div class=\"name\">").concat(escape(item.title), "</div>\n              <div class=\"accor-ctrl\">\n                <img src=\"").concat(escape(_this.properties.expandIcon), "\" class=\"img-fluid default\" alt=\"\">\n                <img src=\"").concat(escape(_this.properties.contractIcon), "\" class=\"img-fluid selected\">\n              </div>\n            </div>\n          </div>\n          <div class=\"accordion-content\" id=\"content-").concat(index, "\" style=\"display: none;\">\n            ").concat(item.content, "\n          </div>\n        </div>");
        });
        html += "</div></div></div>";
        this.domElement.innerHTML = html;
        this.attachEvents();
    };
    McsAccordionWebPart.prototype.attachEvents = function () {
        $(".title-bar").click(function () {
            $(this).toggleClass("selected");
            $(this).siblings(".accordion-content").slideToggle();
        });
    };
    McsAccordionWebPart.prototype.onInit = function () {
        // Initialize items with a default value if undefined
        if (!this.properties.items) {
            this.properties.items = [];
        }
        return this._getEnvironmentMessage().then(function (message) {
        });
    };
    McsAccordionWebPart.prototype._getEnvironmentMessage = function () {
        var _this = this;
        if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
            return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
                .then(function (context) {
                var environmentMessage = '';
                switch (context.app.host.name) {
                    case 'Office': // running in Office
                        environmentMessage = _this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
                        break;
                    case 'Outlook': // running in Outlook
                        environmentMessage = _this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
                        break;
                    case 'Teams': // running in Teams
                    case 'TeamsModern':
                        environmentMessage = _this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
                        break;
                    default:
                        environmentMessage = strings.UnknownEnvironment;
                }
                return environmentMessage;
            });
        }
        return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
    };
    McsAccordionWebPart.prototype.onThemeChanged = function (currentTheme) {
        if (!currentTheme) {
            return;
        }
        var semanticColors = currentTheme.semanticColors;
        if (semanticColors) {
            this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
            this.domElement.style.setProperty('--link', semanticColors.link || null);
            this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
        }
    };
    Object.defineProperty(McsAccordionWebPart.prototype, "dataVersion", {
        get: function () {
            return Version.parse('1.0');
        },
        enumerable: false,
        configurable: true
    });
    McsAccordionWebPart.prototype.getPropertyPaneConfiguration = function () {
        var _this = this;
        var colorChoices = [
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
                            groupFields: __spreadArray([
                                PropertyPaneButton('addItem', {
                                    text: "Add Item",
                                    buttonType: PropertyPaneButtonType.Primary,
                                    onClick: function () { return _this.addItem(); }
                                })
                            ], (this.properties.items || []).map(function (item, index) { return [
                                PropertyPaneTextField("items[".concat(index, "].title"), {
                                    label: "Accordion Name ".concat(index + 1)
                                }),
                                PropertyPaneTextField("items[".concat(index, "].content"), {
                                    label: "Accordion Content ".concat(index + 1),
                                    multiline: true
                                }),
                                PropertyPaneButton("deleteItem".concat(index), {
                                    text: "Delete Item",
                                    buttonType: PropertyPaneButtonType.Normal,
                                    onClick: function () { return _this.deleteItem(index); }
                                })
                            ]; }).reduce(function (acc, val) { return acc.concat(val); }, []), true)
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
    };
    McsAccordionWebPart.prototype.addItem = function () {
        this.properties.items.push({ title: "", content: "" });
        this.context.propertyPane.refresh();
        this.render();
    };
    McsAccordionWebPart.prototype.deleteItem = function (index) {
        this.properties.items.splice(index, 1);
        this.context.propertyPane.refresh();
        this.render();
    };
    return McsAccordionWebPart;
}(BaseClientSideWebPart));
export default McsAccordionWebPart;
//# sourceMappingURL=McsAccordionWebPart.js.map