import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IFeaturedSplitCardProps {
  leftTag: string;
  leftTitle: string;
  leftDescription: string;
  imageUrl: string;
  rightTag: string;
  rightTitle: string;
  rightDescription: string;
  imageAltText: string;
  context: WebPartContext;
  isDarkTheme: boolean;
  hasTeamsContext: boolean;
}