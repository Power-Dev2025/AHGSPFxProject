import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IBannerCarouselProps {
  context: WebPartContext; // REQUIRED
  description?: string;
  isDarkTheme?: boolean;
  environmentMessage?: string;
  hasTeamsContext?: boolean;
  userDisplayName?: string;
}


/*
export interface IBannerImage {
  url: string;
  alt: string;
  caption: string;
}

export interface IBannerCarouselProps {
  images: IBannerImage[];
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
  */
