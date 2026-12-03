import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';

export interface IImageHoverApplicationCustomizerProperties {
  hoverEffect: boolean;
}

// Only images stored in this Site Assets folder get the hover effect
const HOVER_FOLDER: string = '/SiteAssets/HoverCards/';

// The box around an Image web part image (view mode) that comes from HOVER_FOLDER
// The "i" makes the match ignore upper/lower case
const IMAGE_BOX: string =
  `[data-automation-id="imageRead"] figure:has(img[data-sp-originalimgsrc*="${HOVER_FOLDER}" i])`;

export default class ImageHoverApplicationCustomizer
  extends BaseApplicationCustomizer<IImageHoverApplicationCustomizerProperties> {

  public onInit(): Promise<void> {
    // OFF switch: set "hoverEffect": false in Tenant Wide Extensions
    if (this.properties.hoverEffect === false) {
      return Promise.resolve();
    }

    // Don't add the style twice
    const styleId: string = 'imagehover-style';
    if (document.getElementById(styleId)) {
      return Promise.resolve();
    }

    const style: HTMLStyleElement = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      /* Rounded corners so the shadow matches the card shape */
      ${IMAGE_BOX} {
        border-radius: 16px;
        transition: transform 0.25s ease, box-shadow 0.25s ease;
      }

      /* On hover: lift slightly + soft purple-tinted shadow */
      ${IMAGE_BOX}:hover {
        transform: translateY(-4px);
        box-shadow: 0 10px 28px rgba(18, 0, 82, 0.15);
      }

      /* Respect users who turn off animations */
      @media (prefers-reduced-motion: reduce) {
        ${IMAGE_BOX} { transition: none; }
        ${IMAGE_BOX}:hover { transform: none; }
      }

      /* Hide SharePoint's default link shadow overlay on linked images */
      ${IMAGE_BOX} a::before,
      ${IMAGE_BOX} a::after {
        display: none !important;
      }

      /* Hide the top-right link icon button that appears when an image has a link */
      ${IMAGE_BOX} a > button,
      ${IMAGE_BOX} a > [role="button"],
      ${IMAGE_BOX} a > div[class*="linkIcon"],
      ${IMAGE_BOX} a > span[class*="linkIcon"],
      ${IMAGE_BOX} a > div[class*="overlay"],
      ${IMAGE_BOX} a > div[class*="shadow"],
      ${IMAGE_BOX} a > div[class*="gradient"] {
        display: none !important;
      }

      /* Neutralise any inline gradient/shadow applied directly to the anchor wrapper */
      ${IMAGE_BOX} a {
        background: none !important;
        box-shadow: none !important;
      }
    `;
    document.head.appendChild(style);

    return Promise.resolve();
  }
}