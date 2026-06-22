import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import LeftNav, { ILeftNavProps } from './components/LeftNav';

const LOG_SOURCE = 'SolarIctNavApplicationCustomizer';

export const NAV_WIDTH_EXPANDED  = 220;
export const NAV_WIDTH_COLLAPSED = 48;
const SUITE_BAR_HEIGHT = 48;

export interface ISolarIctNavApplicationCustomizerProperties {
  portalUrl: string;
  departments: string;
}

export default class SolarIctNavApplicationCustomizer
  extends BaseApplicationCustomizer<ISolarIctNavApplicationCustomizerProperties> {

  private _navContainer: HTMLDivElement;
  private _styleEl: HTMLStyleElement;
  private _observer: MutationObserver;
  private _collapsed = false;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized SolarIctNavApplicationCustomizer');
    this._injectBaseStyles();
    this._injectSidebar();
    this._startLayoutObserver();
    return Promise.resolve();
  }

  private _injectBaseStyles(): void {
    this._styleEl = document.createElement('style');
    this._styleEl.id = 'solar-ict-nav-styles';
    this._styleEl.textContent = `
      #solar-ict-left-nav {
        position: fixed !important;
        left: 0 !important;
        top: ${SUITE_BAR_HEIGHT}px !important;
        height: calc(100vh - ${SUITE_BAR_HEIGHT}px) !important;
        z-index: 9999 !important;
        overflow-y: auto;
        overflow-x: hidden;
      }
      /* Hide SP quick launch — we replace it */
      div[data-automation-id="quickLaunchNavigation"],
      nav[data-automation-id="quickLaunchNavigation"] { display: none !important; }
      body { overflow-x: hidden !important; }
      div[data-automation-id="siteHeader"] {
        transition: left 0.2s ease, width 0.2s ease !important;
      }
    `;
    document.head.appendChild(this._styleEl);
  }

  private _injectSidebar(): void {
    this._navContainer = document.createElement('div');
    this._navContainer.id = 'solar-ict-left-nav';
    this._navContainer.style.width = NAV_WIDTH_EXPANDED + 'px';
    document.body.insertBefore(this._navContainer, document.body.firstChild);

    const departments = this.properties.departments
      ? this.properties.departments.split(',').map(d => d.trim())
      : ['HR', 'IT', 'Finance', 'Commercial', 'Engineering & Ops', 'R&D'];

    const props: ILeftNavProps = {
      context: this.context,
      portalUrl: this.properties.portalUrl || '',
      departments,
      siteUrl: this.context.pageContext.site.absoluteUrl,
      onCollapseChange: (collapsed: boolean) => this._applyLayout(collapsed),
    };

    ReactDOM.render(React.createElement(LeftNav, props), this._navContainer);
    this._applyLayout(false);
  }

  private _applyLayout(collapsed: boolean): void {
    this._collapsed = collapsed;
    const w = collapsed ? NAV_WIDTH_COLLAPSED : NAV_WIDTH_EXPANDED;
    if (this._navContainer) this._navContainer.style.width = w + 'px';
    document.body.style.paddingLeft = w + 'px';
    document.body.style.boxSizing = 'border-box';
    document.body.style.transition = 'padding-left 0.2s ease';
    this._fixStickyHeader(w);
  }

  private _fixStickyHeader(w: number): void {
    ['div[data-automation-id="siteHeader"]', 'div[data-automation-id="compositeHeaderTopBar"]'].forEach(sel => {
      const el = document.querySelector(sel) as HTMLElement | null;
      if (!el) return;
      const pos = window.getComputedStyle(el).position;
      if (pos === 'fixed' || pos === 'sticky') {
        el.style.left = w + 'px';
        el.style.width = 'calc(100vw - ' + w + 'px)';
        el.style.transition = 'left 0.2s ease, width 0.2s ease';
      }
    });
  }

  private _startLayoutObserver(): void {
    this._observer = new MutationObserver(() =>
      this._fixStickyHeader(this._collapsed ? NAV_WIDTH_COLLAPSED : NAV_WIDTH_EXPANDED)
    );
    this._observer.observe(document.body, { childList: true, subtree: false });
  }

  public onDispose(): void {
    if (this._observer) this._observer.disconnect();
    if (this._navContainer) { ReactDOM.unmountComponentAtNode(this._navContainer); this._navContainer.remove(); }
    if (this._styleEl) this._styleEl.remove();
    document.body.style.paddingLeft = '';
    document.body.style.transition = '';
  }
}
