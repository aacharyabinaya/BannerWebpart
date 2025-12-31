export interface IBannerProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  welcomeMessage: string;
  userName: string;
  imageUrl: string;
  imageHeight: number;
  imageWidth: number;
  onImageUpload: (imageUrl: string) => void;
}