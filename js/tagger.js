// -ing / -ed の品詞を文脈規則で補正する(compromise の判定を上書き)
(function (g) {
  const re = s => new RegExp('^(' + s + ')$');
  const BE = re("am|is|are|was|were|be|been|being|'m|'re|isn't|aren't|wasn't|weren't|it's|he's|she's|that's|i'm|you're|we're|they're");
  const HAVE = re("have|has|had|having|haven't|hasn't|hadn't|i've|we've|they've|you've");
  const ADV = re("not|never|also|just|already|still|always|often|currently|recently|now|ever|being|[a-z]+ly");
  const DEG = re("very|so|too|quite|rather|more|most|extremely|really");
  const DET = re("a|an|the|this|that|these|those|my|your|his|her|its|our|their|some|any|no");
  const PREP = re("of|in|on|at|by|for|without|about|after|before|from|with|to");
  const GERV = re("enjoy|enjoys|enjoyed|avoid|avoids|avoided|finish|finishes|finished|consider|considers|considered|suggest|suggests|suggested|mind|practice|practise|quit|like|likes|liked|love|loves|loved|hate|hates|start|starts|started|begin|begins|began|stop|stops|stopped");
  const LINK = re("seem|seems|seemed|look|looks|looked|feel|feels|felt|become|becomes|became|remain|remains|remained|get|gets|got");
  const EMO = re("interested|excited|tired|bored|surprised|pleased|worried|satisfied|disappointed|confused|interesting|exciting|boring|surprising|amazing|confusing|disappointing|tiring");
  const FIN = re("is|are|was|were|can|could|will|would|may|might|must|should|has|helps|makes|requires|takes");
  function refine(T, text) {
    const gap = i => i < 0 || !T[i] || !T[i + 1] || /[.!?;:,]/.test(text.slice(T[i].b, T[i + 1].a));
    T.forEach((t, i) => {
      const ing = /..ing$/.test(t.w) && /[aeiouy].*ing$/.test(t.w), ed = /..ed$/.test(t.w);
      if (!ing && !ed) return;
      let j = i - 1;
      while (j >= 0 && !gap(j) && ADV.test(T[j].w) && T[j].w !== 'being') j--;
      const start = gap(i - 1), prev = start ? '' : T[i - 1].w;
      const head = j >= 0 && !gap(j) ? T[j].w : '';
      const next = gap(i) ? null : T[i + 1];
      const nounNext = next && next.pos === 'Noun';
      let p = t.pos;
      if (DEG.test(prev) || (LINK.test(head) && EMO.test(t.w))) p = 'Adjective';
      else if (BE.test(head) || head === 'being') p = EMO.test(t.w) && next?.w !== 'by' ? 'Adjective' : 'Verb';
      else if (HAVE.test(head) && ed) p = 'Verb';
      else if (DET.test(prev)) p = nounNext ? 'Adjective' : ing ? 'Noun' : next ? 'Adjective' : p;
      else if (ing && GERV.test(head)) p = 'Noun';
      else if (ing && PREP.test(prev)) p = 'Noun';
      else if (ing && start && next && FIN.test(next.w)) p = 'Noun';
      else if (ing && start && T.slice(i + 1, i + 5).some((x, k) => FIN.test(x.w) && !gap(i + k))) p = 'Noun';
      else if (p === 'Verb' || p === 'Other' || !p) p = 'Verb';
      t.pos = p;
    });
  }
  g.refinePOS = refine;
})(typeof window === 'undefined' ? globalThis : window);
