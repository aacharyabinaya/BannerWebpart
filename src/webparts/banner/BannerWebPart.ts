import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import Banner from './components/Banner';
import { IBannerProps } from './components/IBannerProps';
import { PropertyPaneImageUploadControl } from './controls/PropertyPaneImageUpload';

export interface IBannerWebPartProps {
  welcomeMessage: string;
  imageUrl: string;
  imageHeight: number;
  imageWidth: number;
}

export default class BannerWebPart extends BaseClientSideWebPart<IBannerWebPartProps> {

  private _currentUser: string = '';

  protected onInit(): Promise<void> {
    return super.onInit().then(() => {
      return this._getCurrentUser();
    });
  }

  private _getCurrentUser(): Promise<void> {
    return this.context.spHttpClient
      .get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/currentuser`,
        SPHttpClient.configurations.v1
      )
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then((user: { Title: string }) => {
        this._currentUser = user.Title;
        this.render();
      })
      .catch((error: Error) => {
        console.error('Error fetching current user:', error);
        this._currentUser = 'User';
        this.render();
      });
  }

  public render(): void {
    const bannerProps: IBannerProps = {
      description: this.properties.welcomeMessage,
      isDarkTheme: false,
      environmentMessage: '',
      hasTeamsContext: false,
      userDisplayName: this._currentUser,
      welcomeMessage: this.properties.welcomeMessage || 'Welcome',
      userName: this._currentUser,
      imageUrl: this.properties.imageUrl || '',
      imageHeight: this.properties.imageHeight || 300,
      imageWidth: this.properties.imageWidth || 100
    };

    const element = React.createElement(Banner, bannerProps);

    ReactDom.render(element, this.domElement);
  }

  private _onImageUpload = (imageUrl: string): void => {
    this.properties.imageUrl = imageUrl;
    this.render();
    this.context.propertyPane.refresh();
  };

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
            description: 'Configure your banner settings'
          },
          groups: [
            {
              groupName: 'Banner Settings',
              groupFields: [
                PropertyPaneTextField('welcomeMessage', {
                  label: 'Welcome Message',
                  placeholder: 'Enter welcome message'
                }),
                PropertyPaneImageUploadControl('imageUrl', {
                  label: 'Banner Image',
                  imageUrl: this.properties.imageUrl,
                  onImageUpload: this._onImageUpload.bind(this),
                  
                },"key"),
                PropertyPaneSlider('imageHeight', {
                  label: 'Image Height (px)',
                  min: 100,
                  max: 800,
                  step: 10,
                  showValue: true,
                  value: 300
                }),
                PropertyPaneSlider('imageWidth', {
                  label: 'Image Width (%)',
                  min: 50,
                  max: 100,
                  step: 5,
                  showValue: true,
                  value: 100
                })
              ]
            }
          ]
        }
      ]
    };
  }
}