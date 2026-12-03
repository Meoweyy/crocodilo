
TARGET DECK: {{DECK_NAME}}

<!--
============================================================================
 INSTRUCTIONS FOR THE AI (this comment block is never synced to Anki)
============================================================================
 ROLE
   You are writing formative (learning, not grading) questions for the topic
   below. Each question is a flashcard: the front tests ONE idea, the back
   gives an answer that can be checked and reviewed.

 INPUTS (fill these in before prompting)
   Topic ........... {{TOPIC}}
   Source material . {{SOURCE}}          e.g. lecture slides, PDF, notes file
   Audience level .. {{LEVEL}}           e.g. first exposure / exam revision
   Number of cards . {{N}}
   Card-type mix ... {{MIX}}             e.g. 3 Recall, 3 Why, 2 Calc, 2 MCQ

 FORMAT RULES (these decide whether the Anki sync works; follow exactly)
   1. Every card starts with a "### " heading. The heading is a short label,
      not the question.
   2. The question text sits under the heading, and its LAST line ends with
      " #flashcard".
   3. The answer starts on the VERY NEXT line and is one unbroken blockquote.
      Never leave a truly blank line inside the answer. For visual spacing use
      a line holding just ">". The first blank line ends the card back.
   4. NEVER write "<!--ID: ...-->" lines. The Anki plugin adds them on sync;
      a made-up ID breaks the link between the note and the card.
   5. Maths goes in $inline$ or $$block$$ LaTeX. Code/working goes in fenced
      code blocks inside the blockquote (prefix each line with "> ").
   6. Put exactly one blank line plus "---" between cards.
   6a. The line under each heading links back to that same heading:
         [[<file name without .md>#<heading text without "### ">]]
       Copy the heading text exactly. Keep # | ^ [ ] : out of headings,
       or the link breaks.
   6b. Write money as "USD 65", not "$65". Two $ signs in one card are read
       as a maths formula when the card syncs.

 CONTENT RULES (these decide whether the answers can be reviewed)
   7. One idea per card. If the answer needs "and also...", split the card.
   8. Lead with the answer in bold on the first answer line, then explain.
   9. Every answer ends with a Source line citing where it comes from
      (slide / page / section / timestamp). If the source does not cover it,
      write "Source: not in source, general knowledge" so the reviewer knows
      to check it harder.
  10. Every answer ends with "Status: [ ] unverified". Only the human
      reviewer ticks it to [x] once they have checked it against the source.
  11. Say plainly when you are unsure: add "Confidence: low" and why.
  12. For calculations, show every step so a wrong step can be spotted, and
      finish with a quick sanity check.
  13. For MCQs, make every wrong option a mistake a student would really
      make, and say in the answer which misconception each one catches.
============================================================================
-->

# {{TOPIC}}: Formative Questions

> **How to use:** try each question with the answer covered. After a card
> syncs, check the answer against the cited source and tick `Status`.
> Leave a `Reviewer note:` if something is wrong or unclear.

---

<!-- ======================= CARD TYPE TEMPLATES ======================= -->
<!-- Copy the block for the type you need. Delete any types you don't use. -->

### {{Q-ID}} · Recall · {{short label}}
[[{{file name}}#{{this card's heading}}]]
{{Direct question asking for a definition, fact, or formula.}} #flashcard
> **{{One-line answer.}}**
>
> {{1–3 sentences of context: what it means, and when it is used.}}
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · Why · {{short label}}
[[{{file name}}#{{this card's heading}}]]
Why {{does X happen / is Y true / is Z used instead of W}}? #flashcard
> **{{One-sentence core reason.}}**
>
> {{Explanation from first principles. Show the reasoning step by step.}}
>
> **Key takeaway:** {{the one thing worth remembering}}
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · Calculation · {{short label}}
[[{{file name}}#{{this card's heading}}]]
Given {{inputs with units, and which representation/convention is used}},
find {{the quantity asked for}}. #flashcard
> **Answer: {{final value with units}}**
>
> ```
> Step 1: {{formula}}
> Step 2: {{substitute values}}
> Step 3: {{simplify}}  ->  {{result}}
> ```
>
> **Sanity check:** {{e.g. sign, magnitude, or plugging a simple case back in}}
>
> **Common mistake:** {{the error most people make here}}
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · MCQ · {{short label}}
[[{{file name}}#{{this card's heading}}]]
{{Question stem.}}
- (a) {{option}}
- (b) {{option}}
- (c) {{option}}
- (d) {{option}} #flashcard
> **Answer: ({{letter}}) {{option}}**
>
> | Option | Right/Wrong | Why |
> |---|---|---|
> | (a) | {{✗}} | {{the misconception it catches}} |
> | (b) | {{✓}} | {{why it is correct}} |
> | (c) | {{✗}} | {{the misconception it catches}} |
> | (d) | {{✗}} | {{the misconception it catches}} |
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · Compare · {{short label}}
[[{{file name}}#{{this card's heading}}]]
What is the difference between {{A}} and {{B}}, and when would you use each? #flashcard
> **{{One-line headline difference.}}**
>
> | | {{A}} | {{B}} |
> |---|---|---|
> | {{aspect 1}} | {{…}} | {{…}} |
> | {{aspect 2}} | {{…}} | {{…}} |
> | Use when | {{…}} | {{…}} |
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · Spot the error · {{short label}}
[[{{file name}}#{{this card's heading}}]]
A student wrote: "{{plausible but wrong statement or working}}". What is wrong? #flashcard
> **{{Name the error in one line.}}**
>
> {{Why it is wrong, and the corrected statement or working.}}
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

### {{Q-ID}} · Apply · {{short label}}
[[{{file name}}#{{this card's heading}}]]
In {{a concrete scenario}}, how would you {{use the concept}}? #flashcard
> **{{Recommended approach in one line.}}**
>
> 1. {{step}}
> 2. {{step}}
> 3. {{step}}
>
> **Why this works:** {{link back to the underlying principle}}
>
> *Source: {{slide / page}} · Confidence: {{high/med/low}} · Status: [ ] unverified*

---

<!-- ======================= REVIEW LOG ======================= -->
## Review Log

| Q-ID | Status | Reviewer note |
|---|---|---|
| {{Q-ID}} | ☐ unverified / ☑ correct / ✎ corrected | {{what was changed and why}} |

<!-- ======================= EXAMPLE PROMPT ======================= -->
<!--
Paste into the AI along with this template:

"Using the template in 'Anki Question Template.md', write {{N}} formative
flashcards on {{TOPIC}} from {{SOURCE}}, for {{LEVEL}}. Use this card-type mix:
{{MIX}}. Follow every FORMAT and CONTENT rule in the instructions block.
Output only the filled-in cards (TARGET DECK line + cards + review log)."
-->
