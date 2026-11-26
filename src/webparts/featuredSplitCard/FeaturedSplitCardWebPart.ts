import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneButton,
  PropertyPaneButtonType
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { PropertyFieldFilePicker, IFilePickerResult, IPropertyFieldFilePickerProps } from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import FeaturedSplitCard from './components/FeaturedSplitCard';
import { IFeaturedSplitCardProps } from './components/IFeaturedSplitCardProps';
import * as strings from 'FeaturedSplitCardWebPartStrings';

export interface IFeaturedSplitCardWebPartProps {
  leftTag: string;
  leftTitle: string;
  leftDescription: string;
  imagePickerResult?: IFilePickerResult;
  imageUrl: string;
  rightTag: string;
  rightTitle: string;
  rightDescription: string;
}

export default class FeaturedSplitCardWebPart extends BaseClientSideWebPart<IFeaturedSplitCardWebPartProps> {

  private _isDarkTheme: boolean = false;

  public render(): void {
    const element: React.ReactElement<IFeaturedSplitCardProps> = React.createElement(
      FeaturedSplitCard,
      {
        leftTag: this.properties.leftTag || strings.LeftTagDefault,
        leftTitle: this.properties.leftTitle ?? '',
        leftDescription: this.properties.leftDescription ?? '',
        imageUrl: this.properties.imageUrl ?? '',
        rightTag: this.properties.rightTag || strings.RightTagDefault,
        rightTitle: this.properties.rightTitle ?? '',
        rightDescription: this.properties.rightDescription ?? '',
        imageAltText: strings.ImageAltText,
        context: this.context,
        isDarkTheme: this._isDarkTheme,
        hasTeamsContext: !!this.context.sdks.microsoftTeams
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.LeftGroupName,
              groupFields: [
                PropertyPaneTextField('leftTag', {
                  label: strings.LeftTagLabel,
                  value: strings.LeftTagDefault
                }),
                PropertyPaneTextField('leftTitle', {
                  label: strings.LeftTitleLabel,
                  multiline: true,
                  rows: 3
                }),
                PropertyPaneTextField('leftDescription', {
                  label: strings.LeftDescriptionLabel,
                  multiline: true,
                  rows: 3
                })
              ]
            },
            {
              groupName: strings.ImageGroupName,
              groupFields: this.properties.imageUrl ? [
                {
                  type: 1,
                  targetProperty: 'imagePreview',
                  properties: {
                    key: 'imagePreviewField',
                    onRender: (elem: HTMLElement) => {
                      elem.innerHTML = `
                        <div style="margin-bottom: 8px;">
                          <img src="${this.properties.imageUrl}" style="width: 100%; max-height: 180px; object-fit: cover; border-radius: 6px; border: 1px solid #edebe9;" />
                        </div>
                      `;
                    }
                  }
                },
                PropertyPaneButton('removeImageBtn', {
                  text: strings.RemoveImageButtonText,
                  buttonType: PropertyPaneButtonType.Normal,
                  icon: "Delete",
                  onClick: () => {
                    this.properties.imageUrl = '';
                    this.properties.imagePickerResult = undefined;
                    this.render();
                    this.context.propertyPane.refresh();
                  }
                })
              ] : [
                PropertyFieldFilePicker('imagePickerResult', {
                  context: this.context as unknown as IPropertyFieldFilePickerProps['context'],
                  filePickerResult: this.properties.imagePickerResult as IFilePickerResult,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  onSave: (e: IFilePickerResult) => {
                    this.properties.imagePickerResult = e;
                    this.properties.imageUrl = e ? e.fileAbsoluteUrl : '';
                    this.render();
                    this.context.propertyPane.refresh();
                  },
                  onChanged: (e: IFilePickerResult) => {
                    this.properties.imagePickerResult = e;
                    this.properties.imageUrl = e ? e.fileAbsoluteUrl : '';
                    this.render();
                    this.context.propertyPane.refresh();
                  },
                  key: "imagePickerFieldId",
                  buttonLabel: strings.SelectImageButtonLabel,
                  label: strings.ImageFieldLabel,
                  accepts: [".png", ".jpg", ".jpeg", ".svg", ".webp"]
                })
              ]
            },
            {
              groupName: strings.RightGroupName,
              groupFields: [
                PropertyPaneTextField('rightTag', {
                  label: strings.RightTagLabel,
                  value: strings.RightTagDefault
                }),
                PropertyPaneTextField('rightTitle', {
                  label: strings.RightTitleLabel,
                  multiline: true,
                  rows: 2
                }),
                PropertyPaneTextField('rightDescription', {
                  label: strings.RightDescriptionLabel,
                  multiline: true,
                  rows: 3
                })
              ]
            }
          ]
        }
      ]
    };
  }
}