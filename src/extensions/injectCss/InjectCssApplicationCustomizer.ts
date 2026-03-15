import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { spfi } from '@pnp/sp';
import { SPFx } from '@pnp/sp';

import * as strings from 'InjectCssApplicationCustomizerStrings';
import FeedbackPanel from './components/FeedbackPanel';

const LOG_SOURCE: string = 'InjectCssApplicationCustomizer';

export interface IInjectCssApplicationCustomizerProperties {
  cssurl: string;
}

export default class InjectCssApplicationCustomizer
  extends BaseApplicationCustomizer<IInjectCssApplicationCustomizerProperties> {

  private _hostElement: HTMLDivElement | undefined;

  @override
  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    const sp = spfi().using(SPFx(this.context));

    this._hostElement = document.createElement('div');
    this._hostElement.id = 'spfx-feedback-panel-root';
    document.body.appendChild(this._hostElement);

    ReactDom.render(
      React.createElement(FeedbackPanel, { sp }),
      this._hostElement
    );

    return Promise.resolve();
  }

  @override
  protected onDispose(): void {
    if (this._hostElement) {
      ReactDom.unmountComponentAtNode(this._hostElement);
      this._hostElement.remove();
      this._hostElement = undefined;
    }
  }

}