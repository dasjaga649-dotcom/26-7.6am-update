const fs = require('fs');

// Read the current App.tsx file
let content = fs.readFileSync('src/App.tsx', 'utf8');

// Find the first SVG (client search button) and replace it with conditional logic
content = content.replace(
  /(<button[\s\S]*?className={`search-send-button[^`]*`}[\s\S]*?>)[\s\S]*?(<svg[\s\S]*?<\/svg>)([\s\S]*?<\/button>)/,
  (match, buttonStart, svg, buttonEnd) => {
    return buttonStart + `
                  {!hasInputText ? (
                    // Voice microphone icon
                    <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-5 h-5">
                      <path strokeLinecap="round" strokeLinejoin="round" d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M19 10v2a7 7 0 0 1-14 0v-2" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M12 19v4" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M8 23h8" />
                    </svg>
                  ) : (
                    // Send arrow icon
                    <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-5 h-5">
                      <path strokeLinecap="round" strokeLinejoin="round" d="M6 12L3.269 3.126A59.768 59.768 0 0 21.485 12 59.77 59.77 0 713.27 20.876L5.999 12zm0 0h7.5" />
                    </svg>
                  )}` + buttonEnd;
  }
);

// Write the updated content back
fs.writeFileSync('src/App.tsx', content);
console.log('Successfully updated client search button SVG');
