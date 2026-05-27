import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import CphAdminView from './components/CphAdminView';
import { ICphAdminViewProps } from './components/CphAdminView';

export default class CphAdminViewWebPart
  extends BaseClientSideWebPart<{}> {

  public render(): void {
    const element: React.ReactElement<ICphAdminViewProps> =
      React.createElement(CphAdminView, {
        context: this.context
      });

    ReactDom.render(element, this.domElement);
  }
  protected onDispose(): void {
  ReactDom.unmountComponentAtNode(this.domElement);
}
}