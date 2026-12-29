// The Google script address (ends in /exec). Empty = entries stay on the phone only.
const ENDPOINT = 'https://script.google.com/macros/s/AKfycbxu7TxDSzH8WXYC0nUPfj3sJod3hzRomvcKw55VAZj0vLMOoeSy0hTZ0DlFHCsRQ7re/exec';
// One button per technician. id is the name saved in the Google Sheet.
const PEOPLE = [
  { id: 'مؤمن', ar: 'مؤمن', en: 'مؤمن' },
  { id: 'ElBaraa', ar: 'البراء', en: 'ElBaraa' }
];
