import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'SharePageWebWebPartStrings';
import SharePageWeb from './components/SharePageWeb';
import { ISharePageWebProps } from './components/ISharePageWebProps';
import {SPComponentLoader} from '@microsoft/sp-loader';
require('./SharePageWebWebPart.css'); 
export interface ISharePageWebWebPartProps {
  description: string;
}

export default class SharePageWebWebPart extends BaseClientSideWebPart<ISharePageWebWebPartProps> {

  public render(): void {
    const element: React.ReactElement<ISharePageWebProps> = React.createElement(
      SharePageWeb,
      {
        description: this.properties.description,
        context:this.context,
        spconect:this.context,
        siteUrl: this.context.pageContext.web.absoluteUrl
      }
    );
    

    ReactDom.render(element, this.domElement);
    document.getElementById('copyUrl').addEventListener("click",shareUrl);
  //  document.getElementById('emailUrl').addEventListener("click",shareEmail); 
   document.getElementById('customShareTeamsBTN').classList.add("teams-share-button")
    function shareUrl() {
      let anyNavigator: any;
      anyNavigator = window.navigator;
      anyNavigator.clipboard.writeText(window.location.href);
      document.getElementById("myTooltip").innerHTML = "Link copied";
    } 

    function shareEmail(){
      var pageUrl = window.location.href;
      var pageTitle = document.title;
      window.parent.location.href = "mailto:?subject=Newshub: " + pageTitle + "&body=" +pageUrl;
    }

    SPComponentLoader.loadScript("https://s0.assets-yammer.com/assets/platform_social_buttons.min.js",{globalExportsName:'yam'}).then(()=>{
     
      const yam = window["yam"];
      var options = {
        customButton : true, //false by default. Pass true if you are providing your own button to trigger the share popup
        classSelector: 'yb',//if customButton is true, you must pass the css class name of your button (so we can bind the click event for you)
        defaultMessage: 'My custom Message'
        }; 
       yam.platform.yammerShare();
       document.getElementsByClassName('yj-share-copy')[0].innerHTML = "Viva Engage";
  }); 
  SPComponentLoader.loadScript("https://teams.microsoft.com/share/launcher.js",{globalExportsName:'shareToMicrosoftTeams'}).then(()=>{
    document.getElementById('customShareTeamsBTN').getElementsByTagName('a')[0].innerHTML = "Teams"
}); 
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
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
