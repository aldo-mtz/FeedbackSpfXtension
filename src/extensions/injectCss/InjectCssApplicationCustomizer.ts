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

    this._injectCss();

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

  private _injectCss(): void {
    const lowerUrl: string = document.location.href.toLowerCase();
    if (lowerUrl.indexOf('ode=edit') !== -1 || lowerUrl.indexOf('ssp') !== -1 || lowerUrl.indexOf('_layouts') !== -1) {
      return;
    }

    const cssUrlSite: string = `${window.location.origin}/sites/TestingAldo/SiteAssets/custom2.css`;

    try {
      const head: HTMLElement = document.getElementsByTagName('head')[0] || document.documentElement;
      const customStyle: HTMLLinkElement = document.createElement('link');
      customStyle.href = cssUrlSite;
      customStyle.rel = 'stylesheet';
      customStyle.type = 'text/css';
      head.insertAdjacentElement('beforeend', customStyle);
    } catch (error) {
      console.error(`Failed to load css: ${cssUrlSite}`, error);
    }
  }
}