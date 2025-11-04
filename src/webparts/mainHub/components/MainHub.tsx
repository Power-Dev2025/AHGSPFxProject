import * as React from "react";
import type { IMainHubProps } from "./IMainHubProps";
import AboutAHG from "./AboutAHG";
import QuickLinks from "./QuickLinks";
import Values from "./values";
import Community from "./Community";
import BannerCarousel from "./BannerCarousel";

/*
const images = [
  {
    url: require("../assets/img/mainBanner01.jpg"),
    alt: "Singapore Festival",
    caption: "Singapore International Festival of Arts",
  },
  {
    url: require("../assets/img/mainBanner02.jpg"),
    alt: "Dance Show",
    caption: "Dance Extravaganza",
  },
  {
    url: require("../assets/img/mainBanner03.jpg"),
    alt: "Music Fest",
    caption: "Global Music Night",
  },
  {
    url: require("../assets/img/mainBanner04.jpg"),
    alt: "Art Expo",
    caption: "Modern Art Expo 2025",
  },
];
*/

export default class MainHub extends React.Component<IMainHubProps> {
  public render(): React.ReactElement<IMainHubProps> {
    const webTitle =
      this.props.context?.pageContext?.web?.absoluteUrl || "Unknown Web";
    return (
      <>
        
        <BannerCarousel
  context={this.props.context}
  description="Banner"
  isDarkTheme={false}
  environmentMessage="Production"
  hasTeamsContext={false}
  userDisplayName={this.props.context.pageContext.user.displayName}
/>


        <QuickLinks
          spHttpClient={this.props.context.spHttpClient}
          siteUrl={webTitle}
        />
        <AboutAHG
        siteUrl={webTitle}
          //siteUrl={this.props.context.pageContext.web.absoluteUrl} 
          spHttpClient={this.props.context.spHttpClient}          
/>

        <Values
          description="values"
          isDarkTheme
          environmentMessage="values"
          hasTeamsContext
          userDisplayName="values"
        />
        <Community context={this.props.context} />


        
      </>
    );
  }
}
