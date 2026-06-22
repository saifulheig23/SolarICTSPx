import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';
import SolarIctDashboard, { ISolarIctDashboardProps } from './components/SolarIctDashboard';

export interface ISolarIctDashboardWebPartProps {
  title: string;
  portalUrl: string;
  showWelcome: boolean;
  departments: string;
}

export default class SolarIctDashboardWebPart extends BaseClientSideWebPart<ISolarIctDashboardWebPartProps> {

  private _isDarkTheme = false;

  public render(): void {
    const element: React.ReactElement<ISolarIctDashboardProps> = React.createElement(
      SolarIctDashboard,
      {
        title: this.properties.title || 'Solar ICT Hub Dashboard',
        portalUrl: this.properties.portalUrl || '',
        showWelcome: this.properties.showWelcome !== false,
        departments: (this.properties.departments || 'HR,IT,Finance,Commercial,Engineering & Ops,R&D')
          .split(',').map(d => d.trim()),
        context: this.context,
        isDarkTheme: this._isDarkTheme,
        userDisplayName: this.context.pageContext.user.displayName,
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return super.onInit();
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) return;
    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;
    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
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
          header: { description: 'Solar ICT Hub Dashboard Settings' },
          groups: [
            {
              groupName: 'Display',
              groupFields: [
                PropertyPaneTextField('title', { label: 'Dashboard Title' }),
                PropertyPaneToggle('showWelcome', {
                  label: 'Show Welcome Banner',
                  onText: 'Visible',
                  offText: 'Hidden',
                }),
              ],
            },
            {
              groupName: 'Portal Integration',
              groupFields: [
                PropertyPaneTextField('portalUrl', {
                  label: 'Company Portal URL',
                  placeholder: 'https://portal.solar-ict.com',
                  description: 'Leave blank to hide the portal link',
                }),
              ],
            },
            {
              groupName: 'Departments',
              groupFields: [
                PropertyPaneTextField('departments', {
                  label: 'Active Departments (comma-separated)',
                  placeholder: 'HR,IT,Finance,Commercial,Engineering & Ops,R&D',
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}
