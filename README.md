# Autlik - Office Add-in

Autlik is a Microsoft Word Add-in designed to automatically detect and italicize foreign terms and phrases within your documents. It provides a convenient task pane interface to scan either the selected text or the entire document, applying correct formatting rules based on a curated dictionary.

## Features

- **Scan Selected Text**: Analyze and format only the highlighted text.
- **Scan Entire Document**: Process the complete document in one go.
- **Preview Mode**: See which terms will be formatted before actually making changes.
- **Customizable Options**: 
  - Include or exclude academic terms.
  - Ignore capital letters to prevent changing proper nouns.
- **Built-in Dictionaries**: Uses a predefined list of common foreign phrases and words, while gracefully skipping absorbed Indonesian words.

## Prerequisites

- Node.js (version 16 or higher recommended)
- npm (Node Package Manager)
- Microsoft Word (Desktop client for full debugging experience)

## Getting Started

1. **Install Dependencies**
   Run the following command to install the required packages:
   ```bash
   npm install
   ```

2. **Start the Development Server**
   To start the Webpack development server and sideload the add-in into Microsoft Word, run:
   ```bash
   npm start
   ```
   *This will launch Word automatically with the Autlik add-in loaded in the task pane.*

## Scripts Overview

- `npm start` - Starts the development server and sideloads the add-in.
- `npm run build` - Builds the project for production.
- `npm run build:dev` - Builds the project for development.
- `npm run watch` - Runs Webpack in watch mode for development.
- `npm run lint` - Checks for linting errors using `office-addin-lint`.
- `npm run lint:fix` - Fixes automatically resolvable linting errors.

## Tech Stack

- **TypeScript** & **JavaScript (ES6+)**
- **HTML / CSS**
- **Webpack** & **Babel**
- **Office.js** for Word document manipulation

## License

This project is licensed under the MIT License.
