import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';

import * as strings from 'HerzogThemeInjectorApplicationCustomizerStrings';

const LOG_SOURCE: string = 'HerzogPagesBackgroundColor';
const STYLE_ELEMENT_ID: string = 'herzog-pages-background-color-style';
const BACKGROUND_COLOR: string = '#FFFCF7';
const WHITE_BACKGROUND_PATTERN: RegExp = /^rgba?\(\s*255\s*,\s*255\s*,\s*255\s*(?:,\s*1(?:\.0+)?\s*)?\)$/;
const OVERRIDE_ATTRIBUTE: string = 'data-herzog-bg';

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export type IHerzogThemeInjectorApplicationCustomizerProperties = Record<string, never>;

/** A Custom Action which can be run during execution of a Client Side Application */
export default class HerzogThemeInjectorApplicationCustomizer
  extends BaseApplicationCustomizer<IHerzogThemeInjectorApplicationCustomizerProperties> {

  private _backgroundObserver: MutationObserver | undefined;
  private _pendingRoots: Set<HTMLElement> = new Set<HTMLElement>();
  private _flushHandle: number | undefined;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    this._addPageBackgroundStyle();
    this._replaceWhiteBackgrounds(document.documentElement);
    this._watchForWhiteBackgrounds();

    // Re-scan after SPA navigation (list/library views, page changes).
    this.context.application.navigatedEvent.add(this, (): void => {
      this._queueScan(document.body);
    });

    return Promise.resolve();
  }

  /** Adds a baseline style before the dynamic component scan runs. */
  private _addPageBackgroundStyle(): void {
    if (document.getElementById(STYLE_ELEMENT_ID)) {
      return;
    }

    const styleElement: HTMLStyleElement = document.createElement('style');
    styleElement.id = STYLE_ELEMENT_ID;
    styleElement.textContent = `
      /* Cover the primary modern-page surfaces immediately. */
      #spPageCanvasContent,
      #spPageCanvasContent .SPCanvas-canvas {
        background-color: ${BACKGROUND_COLOR} !important;
      }

      /* Outer app/page chrome containers that carry their own background. */
      .appMain,
      .SPPageChrome-app,
      .SPPageChrome-app > div {
        background-color: ${BACKGROUND_COLOR} !important;
      }

      /* SharePoint site and page headers use independent surface elements. */
      #spSiteHeader,
      #spSiteHeader > div,
      #pageHeader,
      #pageHeader > div,
      [data-automationid='SiteHeader'],
      [data-automationid='SiteHeader'] > div,
      [data-automation-id='SiteHeader'],
      [data-automation-id='SiteHeader'] > div,
      [data-automationid='MinimalHeader'],
      [data-automationid='MinimalHeader'] > div,
      [data-automation-id='MinimalHeader'],
      [data-automation-id='MinimalHeader'] > div,
      [data-automation-id='pageHeader'],
      [data-automation-id='pageHeader'] > div {
        background-color: ${BACKGROUND_COLOR} !important;
      }

      /* Footer, comments, and list/library containers. Verify exact IDs in DevTools. */
      #spSiteFooter,
      #spSiteFooter > div,
      [data-automation-id='pageFooter'],
      [data-automation-id='pageFooter'] > div,
      #CommentsWrapper,
      #CommentsWrapper > div,
      [data-automation-id='CommentsWrapper'],
      [data-automation-id='CommentsWrapper'] > div,
      .commentsWrapper,
      .ms-DetailsList,
      .ms-DetailsHeader,
      .ms-List-surface,
      .ms-List-page,
      .ms-CommandBar {
        background-color: ${BACKGROUND_COLOR} !important;
      }

      div[data-automationid="main-app-content"]{
        background-color: ${BACKGROUND_COLOR} !important;
      }

      div[class="Files-content"] > div{
        background-color: ${BACKGROUND_COLOR} !important;
      }

    .app-container > div[data-automationid="main"]{
        background-color: ${BACKGROUND_COLOR} !important;
        background: ${BACKGROUND_COLOR} !important;
        // display: none !important;
      }
        
      .appMain{
        background-color: ${BACKGROUND_COLOR} !important;
      }

      div[class="sp-App-body"]{
        background-color: ${BACKGROUND_COLOR} !important;
        background: ${BACKGROUND_COLOR} !important;
      }

      /* Marker applied by the scanner. Interactive elements keep their hover state. */
      [${OVERRIDE_ATTRIBUTE}]:not(:is(.ms-DetailsRow, button, a, [role='button'], [role='menuitem'], [role='option']):hover) {
        background-color: ${BACKGROUND_COLOR} !important;
      }
    `;
    document.head.appendChild(styleElement);
  }

  /**
   * Replaces only pure-white CSS backgrounds. This intentionally leaves text,
   * icons, images, and every non-white brand/color treatment untouched.
   */
  private _replaceWhiteBackgrounds(root: ParentNode): void {
    const elements: NodeListOf<HTMLElement> = root.querySelectorAll<HTMLElement>('*');

    elements.forEach((element: HTMLElement): void => {
      this._replaceWhiteBackground(element);
    });

    if (root instanceof HTMLElement) {
      this._replaceWhiteBackground(root);
    }
  }

  private _replaceWhiteBackground(element: HTMLElement): void {
    const tagName: string = element.tagName;
    if (tagName === 'IMG' || tagName === 'SVG' || tagName === 'PATH') {
      return;
    }

    // Drop our earlier override so the element's real, state-dependent colour is evaluated.
    if (element.hasAttribute(OVERRIDE_ATTRIBUTE)) {
      element.removeAttribute(OVERRIDE_ATTRIBUTE);
    }

    const computedStyle: CSSStyleDeclaration = window.getComputedStyle(element);
    if (WHITE_BACKGROUND_PATTERN.test(computedStyle.backgroundColor) && computedStyle.backgroundImage === 'none') {
      element.setAttribute(OVERRIDE_ATTRIBUTE, 'true');
    }
  }

  /** Batches scans and runs a second pass for styles/transitions that settle late. */
  private _queueScan(root: HTMLElement): void {
    this._pendingRoots.add(root);

    if (this._flushHandle !== undefined) {
      return;
    }

    this._flushHandle = window.requestAnimationFrame((): void => {
      this._flushHandle = undefined;
      const roots: HTMLElement[] = Array.from(this._pendingRoots);
      this._pendingRoots.clear();

      roots.forEach((root: HTMLElement): void => {
        if (root.isConnected) {
          this._replaceWhiteBackgrounds(root);
        }
      });

      window.setTimeout((): void => {
        roots.forEach((root: HTMLElement): void => {
          if (root.isConnected) {
            this._replaceWhiteBackgrounds(root);
          }
        });
      }, 300);
    });
  }

  /** Reapplies the white-background replacement to dynamic SharePoint UI and web parts. */
  private _watchForWhiteBackgrounds(): void {
    this._backgroundObserver?.disconnect();
    this._backgroundObserver = new MutationObserver((mutations: MutationRecord[]): void => {
      mutations.forEach((mutation: MutationRecord): void => {
        if (mutation.type === 'attributes' && mutation.target instanceof HTMLElement) {
          // A class/style change can alter the element and its children's backgrounds.
          this._queueScan(mutation.target);
        }

        mutation.addedNodes.forEach((node: Node): void => {
          if (node instanceof HTMLElement) {
            this._queueScan(node);
          }
        });
      });
    });

    this._backgroundObserver.observe(document.body, {
      attributes: true,
      attributeFilter: ['class', 'style'],
      childList: true,
      subtree: true
    });
  }
}








// import { Log } from '@microsoft/sp-core-library';
// import {
//   BaseApplicationCustomizer
// } from '@microsoft/sp-application-base';

// import * as strings from 'HerzogThemeInjectorApplicationCustomizerStrings';

// const LOG_SOURCE: string = 'HerzogPagesBackgroundColor';
// const STYLE_ELEMENT_ID: string = 'herzog-pages-background-color-style';
// const BACKGROUND_COLOR: string = '#FFFCF7';
// const WHITE_BACKGROUND_PATTERN: RegExp = /^rgba?\(\s*255\s*,\s*255\s*,\s*255\s*(?:,\s*1(?:\.0+)?\s*)?\)$/;
// const OVERRIDE_ATTRIBUTE: string = 'data-herzog-bg';

// /**
//  * If your command set uses the ClientSideComponentProperties JSON input,
//  * it will be deserialized into the BaseExtension.properties object.
//  * You can define an interface to describe it.
//  */
// export type IHerzogThemeInjectorApplicationCustomizerProperties = Record<string, never>;

// /** A Custom Action which can be run during execution of a Client Side Application */
// export default class HerzogThemeInjectorApplicationCustomizer
//   extends BaseApplicationCustomizer<IHerzogThemeInjectorApplicationCustomizerProperties> {

//   private _backgroundObserver: MutationObserver | undefined;
//   private _pendingRoots: Set<HTMLElement> = new Set<HTMLElement>();
//   private _flushHandle: number | undefined;

//   public onInit(): Promise<void> {
//     Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

//     this._addPageBackgroundStyle();
//     this._replaceWhiteBackgrounds(document.documentElement);
//     this._watchForWhiteBackgrounds();

//     // Re-scan after SPA navigation (list/library views, page changes).
//     this.context.application.navigatedEvent.add(this, (): void => {
//       this._queueScan(document.body);
//     });

//     return Promise.resolve();
//   }

//   /** Adds a baseline style before the dynamic component scan runs. */
//   private _addPageBackgroundStyle(): void {
//     if (document.getElementById(STYLE_ELEMENT_ID)) {
//       return;
//     }

//     const styleElement: HTMLStyleElement = document.createElement('style');
//     styleElement.id = STYLE_ELEMENT_ID;
//     styleElement.textContent = `
//       /* Cover the primary modern-page surfaces immediately. */
//       #spPageCanvasContent,
//       #spPageCanvasContent .SPCanvas-canvas {
//         background-color: ${BACKGROUND_COLOR} !important;
//       }

//       /* SharePoint site and page headers use independent surface elements. */
//       #spSiteHeader,
//       #spSiteHeader > div,
//       #pageHeader,
//       #pageHeader > div,
//       [data-automationid='SiteHeader'],
//       [data-automationid='SiteHeader'] > div,
//       [data-automation-id='SiteHeader'],
//       [data-automation-id='SiteHeader'] > div,
//       [data-automationid='MinimalHeader'],
//       [data-automationid='MinimalHeader'] > div,
//       [data-automation-id='MinimalHeader'],
//       [data-automation-id='MinimalHeader'] > div,
//       [data-automation-id='pageHeader'],
//       [data-automation-id='pageHeader'] > div {
//         background-color: ${BACKGROUND_COLOR} !important;
//       }

//       /* Footer, comments, and list/library containers. Verify exact IDs in DevTools. */
//       #spSiteFooter,
//       #spSiteFooter > div,
//       [data-automation-id='pageFooter'],
//       [data-automation-id='pageFooter'] > div,
//       #CommentsWrapper,
//       #CommentsWrapper > div,
//       [data-automation-id='CommentsWrapper'],
//       [data-automation-id='CommentsWrapper'] > div,
//       .commentsWrapper,
//       .ms-DetailsList,
//       .ms-DetailsHeader,
//       .ms-List-surface,
//       .ms-List-page,
//       .ms-CommandBar {
//         background-color: ${BACKGROUND_COLOR} !important;
//       }

//       /* Marker applied by the scanner. Interactive elements keep their hover state. */
//       [${OVERRIDE_ATTRIBUTE}]:not(:is(.ms-DetailsRow, button, a, [role='button'], [role='menuitem'], [role='option']):hover) {
//         background-color: ${BACKGROUND_COLOR} !important;
//       }
//     `;
//     document.head.appendChild(styleElement);
//   }

//   /**
//    * Replaces only pure-white CSS backgrounds. This intentionally leaves text,
//    * icons, images, and every non-white brand/color treatment untouched.
//    */
//   private _replaceWhiteBackgrounds(root: ParentNode): void {
//     const elements: NodeListOf<HTMLElement> = root.querySelectorAll<HTMLElement>('*');

//     elements.forEach((element: HTMLElement): void => {
//       this._replaceWhiteBackground(element);
//     });

//     if (root instanceof HTMLElement) {
//       this._replaceWhiteBackground(root);
//     }
//   }

//   private _replaceWhiteBackground(element: HTMLElement): void {
//     const tagName: string = element.tagName;
//     if (tagName === 'IMG' || tagName === 'SVG' || tagName === 'PATH') {
//       return;
//     }

//     // Drop our earlier override so the element's real, state-dependent colour is evaluated.
//     if (element.hasAttribute(OVERRIDE_ATTRIBUTE)) {
//       element.removeAttribute(OVERRIDE_ATTRIBUTE);
//     }

//     const computedStyle: CSSStyleDeclaration = window.getComputedStyle(element);
//     if (WHITE_BACKGROUND_PATTERN.test(computedStyle.backgroundColor) && computedStyle.backgroundImage === 'none') {
//       element.setAttribute(OVERRIDE_ATTRIBUTE, 'true');
//     }
//   }

//   /** Batches scans and runs a second pass for styles/transitions that settle late. */
//   private _queueScan(root: HTMLElement): void {
//     this._pendingRoots.add(root);

//     if (this._flushHandle !== undefined) {
//       return;
//     }

//     this._flushHandle = window.requestAnimationFrame((): void => {
//       this._flushHandle = undefined;
//       const roots: HTMLElement[] = Array.from(this._pendingRoots);
//       this._pendingRoots.clear();

//       roots.forEach((root: HTMLElement): void => {
//         if (root.isConnected) {
//           this._replaceWhiteBackgrounds(root);
//         }
//       });

//       window.setTimeout((): void => {
//         roots.forEach((root: HTMLElement): void => {
//           if (root.isConnected) {
//             this._replaceWhiteBackgrounds(root);
//           }
//         });
//       }, 300);
//     });
//   }

//   /** Reapplies the white-background replacement to dynamic SharePoint UI and web parts. */
//   private _watchForWhiteBackgrounds(): void {
//     this._backgroundObserver?.disconnect();
//     this._backgroundObserver = new MutationObserver((mutations: MutationRecord[]): void => {
//       mutations.forEach((mutation: MutationRecord): void => {
//         if (mutation.type === 'attributes' && mutation.target instanceof HTMLElement) {
//           // A class/style change can alter the element and its children's backgrounds.
//           this._queueScan(mutation.target);
//         }

//         mutation.addedNodes.forEach((node: Node): void => {
//           if (node instanceof HTMLElement) {
//             this._queueScan(node);
//           }
//         });
//       });
//     });

//     this._backgroundObserver.observe(document.body, {
//       attributes: true,
//       attributeFilter: ['class', 'style'],
//       childList: true,
//       subtree: true
//     });
//   }
// }