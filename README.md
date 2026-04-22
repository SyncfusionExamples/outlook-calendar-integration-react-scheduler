# outlook-calendar-integration-react-scheduler

A React-based scheduling application that seamlessly integrates with Microsoft Outlook calendar, enabling users to view, manage, and synchronize their calendar events using Syncfusion's powerful React Scheduler component.

## Features

- **Outlook Calendar Integration**: Connect and sync events with your Microsoft Outlook account
- **React Scheduler Component**: Leverage the powerful Syncfusion React Scheduler for event management
- **Real-time Synchronization**: Automatically sync calendar changes between Outlook and the application
- **Event Management**: Create, edit, and delete calendar events with an intuitive interface
- **Multi-account Support**: Work with personal Microsoft accounts and Microsoft work/school accounts

## Prerequisites

- **Node.js**: Version 18 or higher
- **Microsoft Account**: A personal Microsoft account or Microsoft work/school account with Outlook calendar access
- **Basic JavaScript/React Knowledge**: Familiarity with React development fundamentals
- **Microsoft App Registration**: Azure AD application credentials for OAuth authentication

## Installation

1. **Clone the repository**:
   ```bash
   git clone <repository-url>
   cd outlook-calendar-integration-react-scheduler
   ```

2. **Install dependencies**:
   ```bash
   npm install
   ```

## Configuration

### Set up Application (Client) ID

1. Register your application in Azure AD to obtain your client ID
2. Open the `config.ts` file in your project
3. Replace **YOUR_APP_ID** with your generated Azure AD application ID:
   ```typescript
   const CONFIG = {
     appId: 'YOUR_APP_ID'
   };
   ```

## Usage

1. **Start the development server**:
   ```bash
   npm start
   ```

2. **Access the application**:
   - Open your browser and navigate to [http://localhost:3000](http://localhost:3000)
   - The application runs in development mode with hot module reloading

3. **Connect to Outlook**:
   - Sign in with your Microsoft account
   - Authorize the application to access your Outlook calendar
   - Begin managing your calendar events

## Documentation

For detailed information about the Syncfusion React Scheduler component, visit:

- **React Introduction**: https://ej2.syncfusion.com/react/documentation/introduction
- **React Schedule Component**: https://ej2.syncfusion.com/react/documentation/schedule/getting-started

## Support

For issues, questions, or contributions, please refer to the project repository or contact Syncfusion support.