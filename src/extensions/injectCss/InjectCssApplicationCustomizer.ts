import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';

import * as strings from 'InjectCssApplicationCustomizerStrings';

const LOG_SOURCE: string = 'InjectCssApplicationCustomizer';

export interface IInjectCssApplicationCustomizerProperties {
  cssurl: string;
}

export default class InjectCssApplicationCustomizer
  extends BaseApplicationCustomizer<IInjectCssApplicationCustomizerProperties> {

  @override
  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    const userName = this.context.pageContext.user.displayName;
    console.log(`Current user: ${userName}`);


    const cssUrlSite = window.location.origin+"/sites/PortalWeb-Data/SiteAssets/custom2.css"; // Constr
    const cssAdminUrlSite = window.location.origin+"/sites/PortalWeb-Data/SiteAssets/custom2Admins.css"; // Constr

    if ( document.location.href.toLowerCase().indexOf("ode=edit") !== -1 || document.location.href.toLowerCase().indexOf("ssp") !== -1   || document.location.href.toLowerCase().indexOf("_layouts") !== -1 ) {
      // do nothing
    }
      else {

        
        try {
    // if (cssUrl) {
        // inject the style sheet
        const head: HTMLElement = document.getElementsByTagName("head")[0] || document.documentElement;
        const customStyle: HTMLLinkElement = document.createElement("link");

        if (userName.toLowerCase().indexOf("wassim") !== -1 || userName.toLowerCase().indexOf("portal webdata") !== -1) {
          customStyle.href = cssAdminUrlSite;
        } else {
          customStyle.href = cssUrlSite;
        }
        customStyle.rel = "stylesheet";
        customStyle.type = "text/css";
        head.insertAdjacentElement("beforeend", customStyle);
    // }
  } catch (error) {
    console.error(`Failed to load css: ${cssUrlSite}`, error);
  }
}
    await super.onInit();
        console.log("SPFx extension has finished loading");
        await this.delay(2500).then(() => {
          console.log("SPFx extension has finished loading after delay"); 
          this.executeCustomScript();
          return Promise.resolve();
        }
        );
    }

    private delay(milliseconds: number): Promise<void> {
      return new Promise((resolve) => {
          setTimeout(resolve, milliseconds);
      });
  }

  
    private executeCustomScript(): void {
      // Your custom JavaScript logic here
      console.log("Executing custom script...");



    // const cssUrl: string = this.properties.cssurl;
    // const currentSiteUrl = window.location.origin; // Gets the base URL of the current site
    // Generate a random number with a maximum of 5 digits
    const randomNumber = Math.floor(Math.random() * 1000);
    const jsUrlSite = window.location.origin + `/sites/PortalWeb-Data/SiteAssets/custom2.js?rand=`+randomNumber; // Constr

        // https://infoavan.sharepoint.com/sites/PortalWeb-Data/SiteAssets/custom2.css
    // const cssUrlSite = window.location.origin+"/sites/PortalWeb-Data/SiteAssets/custom2.css"; // Constr

    if ( document.location.href.indexOf("ode=Edit") !== -1 || document.location.href.indexOf("ssp") !== -1 ) {
      // do nothing
    }
      else {

  //       try {
  //   // if (cssUrl) {
  //       // inject the style sheet
  //       const head: HTMLElement = document.getElementsByTagName("head")[0] || document.documentElement;
  //       const customStyle: HTMLLinkElement = document.createElement("link");
  //       customStyle.href = cssUrlSite;
  //       customStyle.rel = "stylesheet";
  //       customStyle.type = "text/css";
  //       head.insertAdjacentElement("beforeend", customStyle);
  //   // }
  // } catch (error) {
  //   console.error(`Failed to load css: ${cssUrlSite}`, error);
  // }
      try {
        const head = document.getElementsByTagName("head")[0] || document.documentElement;
        const customScript = document.createElement("script");
        
        customScript.src = jsUrlSite;       // Set the JavaScript file URL
        customScript.type = "text/javascript"; // Specify the script type
        customScript.async = true;          // Load the script asynchronously
        // customScript.async = false;        // Disable asynchronous loading
        // customScript.defer = false; 
        
        head.insertAdjacentElement("beforeend", customScript); // Add the script to the <head>
        console.log(`Script loaded successfully: ${jsUrlSite}`);

      //   document.addEventListener("DOMContentLoaded", function () {
      //     // Wait for 1 second after the DOM is fully loaded
      //       // Select all elements with the class 'ms-ContextualMenu-itemText'
      //       setTimeout(() => {
      //       const menuItems = document.querySelectorAll(".ms-ContextualMenu-itemText");
        
      //       if (menuItems.length === 0) {
      //         console.log("Menu items not found, retrying in 1 second...");
           
      //           const retryMenuItems = document.querySelectorAll(".ms-ContextualMenu-itemText");
      //           retryMenuItems.forEach((menuItem) => {
      //             const text = menuItem.textContent?.trim();
      //             if (text === "English") {
      //               menuItem.textContent = "EN";
      //             } else if (text === "Español") {
      //               menuItem.textContent = "ES";
      //             }
      //           });
      //           console.log("Labels updated after retry.");
             
      //       }
      //       // menuItems.forEach((menuItem) => {
      //       //   const text = menuItem.textContent?.trim();
      //       //   // Check the text and make the necessary changes
      //       //   if (text === "English") {
      //       //     menuItem.textContent = "EN";
      //       //   } else if (text === "Español") {
      //       //     menuItem.textContent = "ES";
      //       //   }
      //       // });
        
      //         // Use a wildcard to select the div with a class that starts with 'actionsWrapper-'
      //         // const actionsWrapper = document.querySelector("[class^='actionsWrapper-']"); // Select any class that starts with 'actionsWrapper-'
            
      //           function checkAndRetry() {
      //             const actionsWrapper = document.querySelector("[class^='actionsWrapper-']"); // Look for any class that starts with 'actionsWrapper-'
      //             if (actionsWrapper) {
      //               console.log("actionsWrapper found:", actionsWrapper);
              
      //               fetch('https://infoavan.sharepoint.com/sites/PortalWeb-Data/_api/web/currentuser', {
      //                 method: "GET",
      //                 headers: {
      //                   Accept: "application/json;odata=verbose"
      //                 }
      //               })
      //                 .then((response) => response.json())
      //                 .then((data) => {
      //                   const userEmail = data.d.Email;
      //                   console.log("Current user's email:", userEmail);
      //                   const profilePictureContainer = document.createElement("div");
      //                   profilePictureContainer.style.width = "30px";
      //                   // profilePictureContainer.style.height = "50px";
      //                   profilePictureContainer.style.borderRadius = "50%";
      //                   profilePictureContainer.style.overflow = "hidden";
      //                   profilePictureContainer.style.display = "flex";
      //                   profilePictureContainer.style.justifyContent = "center";
      //                   profilePictureContainer.style.alignItems = "center";
      //                   profilePictureContainer.style.border = "1px solid #ddd";
                    
      //                   // Create the img element for the profile picture
      //                   const profilePicture = document.createElement("img");
      //                   profilePicture.src = "https://infoavan.sharepoint.com/_layouts/15/userphoto.aspx?size=S&accountName="+userEmail;
      //                   profilePicture.alt = "Profile Picture";
      //                   profilePicture.style.width = "100%";
      //                   profilePicture.style.height = "100%";
      //                   profilePicture.style.objectFit = "cover";
                    
      //                   // Append the img into the container
      //                   profilePictureContainer.appendChild(profilePicture);
                    
      //                   // Append the container into the div
      //                   actionsWrapper.appendChild(profilePictureContainer);
                    
      //                   console.log("Profile picture added successfully.");
      //                 })
      //                 .catch((error) => {
      //                   console.error("Error fetching user info:", error);
      //                 });

      //             } else {
      //               console.log("actionsWrapper not found, retrying...");
      //               setTimeout(checkAndRetry, 1000); // Retry every 1 second
      //             }
      //           }
              
      //           checkAndRetry(); // Start the process
  
      // }, 3000);
      // });
      

      } catch (error) {
        console.error('Failed script');
      }
    
  }
}
}


// document.addEventListener("DOMContentLoaded", function () {
//   // Selecciona todos los elementos que contengan la clase 'ms-ContextualMenu-itemText'
//   const menuItems = document.querySelectorAll(".ms-ContextualMenu-itemText");

//   menuItems.forEach((menuItem) => {
//     const text = menuItem.textContent?.trim();
//     // Verifica el texto y realiza los cambios necesarios
//     if (text === "English") {
//       menuItem.textContent = "EN";
//     } else if (text === "Español") {
//       menuItem.textContent = "ES";
//     }
//   });
// });



// document.addEventListener("DOMContentLoaded", function() {
//   const menuItem = document.querySelector(".ms-ContextualMenu-itemText.label-275");
//   if (menuItem) {
//     menuItem.textContent = "ES"; // Cambiar el texto a "ES"
//   }
// });

// document.addEventListener("DOMContentLoaded", function () {
//   function checkAndRetry() {
//     const actionsWrapper = document.querySelector("[class^='actionsWrapper-']"); // Look for any class that starts with 'actionsWrapper-'
//                   if (actionsWrapper) {
//                     console.log("actionsWrapper found in extension:", actionsWrapper);
              
//                     fetch('https://infoavan.sharepoint.com/sites/PortalWeb-Data/_api/web/currentuser', {
//                       method: "GET",
//                       headers: {
//                         Accept: "application/json;odata=verbose"
//                       }
//                     })
//                       .then((response) => response.json())
//                       .then((data) => {
//                         const userEmail = data.d.Email;
//                         console.log("Current user's email:", userEmail);
//                         const profilePictureContainer = document.createElement("div");
//                         profilePictureContainer.style.width = "30px";
//                         // profilePictureContainer.style.height = "50px";
//                         profilePictureContainer.style.borderRadius = "50%";
//                         profilePictureContainer.style.overflow = "hidden";
//                         profilePictureContainer.style.display = "flex";
//                         profilePictureContainer.style.justifyContent = "center";
//                         profilePictureContainer.style.alignItems = "center";
//                         profilePictureContainer.style.border = "1px solid #ddd";
                    
//                         // Create the img element for the profile picture
//                         const profilePicture = document.createElement("img");
//                         profilePicture.src = "https://infoavan.sharepoint.com/_layouts/15/userphoto.aspx?size=S&accountName="+userEmail;
//                         profilePicture.alt = "Profile Picture";
//                         profilePicture.style.width = "100%";
//                         profilePicture.style.height = "100%";
//                         profilePicture.style.objectFit = "cover";
                    
//                         // Append the img into the container
//                         profilePictureContainer.appendChild(profilePicture);
                    
//                         // Append the container into the div
//                         actionsWrapper.appendChild(profilePictureContainer);
                    
//                         console.log("Profile picture added successfully.");
//                       })
//                       .catch((error) => {
//                         console.error("Error fetching user info:", error);
//                       });

//                   } else {
//                     console.log("actionsWrapper not found, retrying...");
//       setTimeout(checkAndRetry, 1000); // Retry every 1 second
//     }
//   }

//   checkAndRetry(); // Start the process
// });