import * as React from "react";
import * as ReactDom from "react-dom";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import MainHub from "./components/MainHub";
import { IMainHubProps } from "./components/IMainHubProps";
 
export default class MainHubWebPart extends BaseClientSideWebPart<{}> {
  public render(): void {
    const element: React.ReactElement<IMainHubProps> = React.createElement(
      MainHub,
      {
        context: this.context,
      }
    );
 
    ReactDom.render(element, this.domElement);
  }
 
  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}