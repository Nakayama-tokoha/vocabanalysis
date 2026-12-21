const nlp = require('compromise'); require('../js/tagger.js');
const cases = [ // [文, 語, 期待する品詞]
['She is accepting the offer.','accepting','Verb'],['Accepting change is hard.','accepting','Noun'],
['He left without accepting it.','accepting','Noun'],['The offer was accepted by all.','accepted','Verb'],
['It is an accepted theory.','accepted','Adjective'],['I enjoy swimming.','swimming','Noun'],
['They have finished the work.','finished','Verb'],['I am very interested.','interested','Adjective'],
['The crying baby woke up.','crying','Adjective'],['The man standing there is tall.','standing','Verb'],
['Are you coming tonight?','coming','Verb'],['The meeting was long.','meeting','Noun']];
let ok = 0;
for (const [s, w, want] of cases) {
  const terms = nlp(s).json().flatMap(x => x.terms);
  const T = [...s.matchAll(/[A-Za-z']+/g)].map(m => {
    const x = terms.find(t => t.text.toLowerCase() === m[0].toLowerCase());
    const pos = ['Pronoun','Determiner','Preposition','Adverb','Adjective','Verb','Noun'].find(p => x?.tags.includes(p)) || 'Other';
    return { w: m[0].toLowerCase(), a: m.index, b: m.index + m[0].length, pos };
  });
  refinePOS(T, s);
  const got = T.find(t => t.w === w).pos;
  if (got === want) ok++; else console.log('NG', s, got, 'expected', want);
}
console.log(ok + '/' + cases.length);
