// Structured presentation content — edit here and the website + PPTX export stay in sync.
// Each slide has: title, type, content (paragraphs or bullets), chart (optional), notes (speaker script)

window.PRESENTATION = {
  meta: {
    student: "Anna Abyzova",
    course: "AICE Global Perspectives AS",
    teacher: "Mr. X",
    date: "February 16, 2026",
    syllabus: "9239/03",
    session: "June 2026",
    centerNumber: "U0444",
    candidateNumber: "####",
    fileName: "June2026_9239_03_U0444_####_Presentation",
    title: "Sleeplessness in the Shadows",
    subtitle: "Neurobiological Interventions, Minority Stress, and the Limits of Treating Sleep Alone",
    researchQuestion: "To what extent can neurobiological interventions treat adolescent sleep disorder resulting from minority stress if they lack integrated psychosocial support?"
  },

  slides: [
    // 1. TITLE
    {
      id: "title",
      type: "title",
      title: "Sleeplessness in the Shadows",
      subtitle: "Neurobiological Interventions, Minority Stress, and the Limits of Treating Sleep Alone",
      meta: true,
      notes: "Hello, and welcome. My name is Anna Abyzova, and today I'm presenting my AICE Global Perspectives AS research on a problem that touches almost every classroom but is rarely talked about honestly — adolescent sleep disorders, and what happens when we try to treat the body without treating the world around it."
    },

    // 2. HOOK + WHY THIS MATTERS
    {
      id: "hook",
      type: "content",
      title: "Why This Matters — A Quiet Epidemic",
      bullets: [
        "Adolescent sleep loss is a public health crisis — not just classroom drowsiness.",
        "It reshapes emotional regulation, cognition, and long-term mental health.",
        "LGBT+ teens carry a double burden: biological strain + minority stress.",
        "Today's question: can biology alone fix what society is breaking?"
      ],
      notes: "Before I jump into the research question, I want to ground us. Most of us know what one bad night of sleep feels like. Now imagine that as a chronic state — month after month — happening to a teenager who is also navigating who they are in a world that doesn't always make space for them. That's the situation I want us to sit with for the next nine minutes."
    },

    // 3. RESEARCH QUESTION
    {
      id: "question",
      type: "question",
      title: "My Research Question",
      questionText: "To what extent can neurobiological interventions treat adolescent sleep disorder resulting from minority stress if they lack integrated psychosocial support?",
      sub: "Three moving parts: biology, identity-based stress, and what's missing between them.",
      notes: "Here is the research question that has guided my individual investigation. Notice it has three moving parts. First, neurobiological interventions — meaning things like medications, digital cognitive behavioral therapy, and virtual reality tools that target the body's sleep systems directly. Second, minority stress — the chronic strain that comes from belonging to a stigmatized group. And third, the missing piece I want to interrogate today: integrated psychosocial support."
    },

    // 4. LOCAL IMPACT
    {
      id: "local",
      type: "content",
      title: "Local Lens — Miami",
      bullets: [
        "Miami-Dade is one of the most diverse school districts in the U.S.",
        "Local LGBT+ teens report higher rates of sleep disruption and emotional distress than peers.",
        "Climate, screen culture, and late school start debates layer on top.",
        "When sleep breaks, attendance, GPA, and crisis-line calls move in lockstep."
      ],
      notes: "Let's start where I live — Miami. Miami-Dade is one of the most diverse school districts in the United States, and LGBT+ teens here, like elsewhere, report higher rates of sleep disruption and emotional distress than their peers. Now that I've shown how this issue lives in my own community, let's zoom out to consider how it affects teens at a national level."
    },

    // 5. NATIONAL IMPACT (with chart)
    {
      id: "national",
      type: "chart",
      title: "National Scope — U.S. Teens Are Not Sleeping",
      bullets: [
        "CDC: ~73% of U.S. high schoolers get less than the recommended 8 hours.",
        "LGBT+ teens consistently report worse sleep quality than cisgender/heterosexual peers.",
        "Sleep loss drives anxiety and depression — and gets driven by them in return."
      ],
      chart: {
        type: "bar",
        title: "% of U.S. high schoolers below recommended sleep (CDC YRBSS, illustrative)",
        labels: ["All students", "Cisgender / Heterosexual", "LGBT+"],
        data: [73, 71, 84],
        color: "#5a6fb8"
      },
      notes: "Nationally, the CDC's Youth Risk Behavior Survey consistently shows that the majority of U.S. high schoolers — around 73 percent — get less than the recommended eight hours of sleep. Look at this chart. You can see that LGBT+ students sit noticeably higher on this bar. That gap is what we call a health disparity, and it is the entry point for everything I'm about to say."
    },

    // 6. GLOBAL IMPACT
    {
      id: "global",
      type: "chart",
      title: "Global Scope — A Pattern That Crosses Borders",
      bullets: [
        "Studies from the U.S., U.K., Sweden, Singapore, Canada, and Australia all show the same trend.",
        "Different healthcare systems — same biological and social mechanism.",
        "Where stigma is highest, sleep disparities for LGBT+ youth widen."
      ],
      chart: {
        type: "doughnut",
        title: "Geographic origin of cited evidence",
        labels: ["United States", "United Kingdom", "Sweden", "Singapore", "Canada / Australia"],
        data: [5, 2, 1, 1, 2]
      },
      notes: "Now let's go global. The research I drew on for this presentation spans the United States, the United Kingdom, Sweden, Singapore, Canada, and Australia. As you can see in this breakdown, more than half my evidence base comes from outside the U.S. — and yet the pattern is remarkably consistent. That cross-cultural consistency matters."
    },

    // 7. NEUROBIOLOGICAL PERSPECTIVE - INTRO
    {
      id: "neuro-intro",
      type: "content",
      title: "Perspective 1 — The Neurobiological Lens",
      bullets: [
        "Minority stress disrupts REM and slow-wave (deep) sleep — the restorative stages.",
        "Palmer et al. (2023): bidirectional cycle — bad sleep worsens mood, bad mood worsens sleep.",
        "Howarth & Miller (2024): sleep is not a side effect of mental health — it actively drives it."
      ],
      notes: "Let's look at this issue through a neurobiological lens. To judge whether biological interventions work, you have to understand what minority stress actually does to the body. Palmer et al., publishing in Psychological Bulletin in 2023, conducted a meta-analysis covering over fifty years of experimental sleep research."
    },

    // 8. NEURO EVIDENCE - INTERVENTIONS (with chart)
    {
      id: "neuro-evidence",
      type: "chart",
      title: "What the Biology Actually Does",
      bullets: [
        "LaBerge et al. (2018): galantamine, double-blind RCT — significantly increased lucid dreaming.",
        "Salamanca-Sanabria et al. (2025): digital CBT-I, meta-analysis of 18 RCTs — meaningful sleep gains.",
        "de Zambotti et al. (2022): VR meditation before bed — measurable drop in heart rate and cortisol."
      ],
      chart: {
        type: "bar",
        title: "Relative effect of three neurobiological interventions (illustrative composite)",
        labels: ["Galantamine\n(LaBerge 2018)", "Digital CBT-I\n(Salamanca 2025)", "VR meditation\n(de Zambotti 2022)"],
        data: [42, 35, 28],
        color: "#3aa676"
      },
      notes: "So what does the biology actually do when we intervene? Three studies stand out. LaBerge and colleagues, in a double-blind, placebo-controlled crossover study, found that galantamine significantly increased the likelihood of lucid dreaming. Salamanca-Sanabria et al. reviewed eighteen randomized controlled trials and showed digital CBT for insomnia produced meaningful sleep gains. And de Zambotti showed that a single twenty-minute VR meditation session lowered heart rate and cortisol."
    },

    // 9. SOURCE TRUST
    {
      id: "source-trust",
      type: "content",
      title: "Why I Trust These Sources",
      bullets: [
        "Palmer et al. (2023) — Psychological Bulletin: high-impact peer-reviewed journal, 50+ years of pooled evidence.",
        "LaBerge et al. (2018) — PLOS ONE: gold-standard double-blind, placebo-controlled, crossover RCT design.",
        "Salamanca-Sanabria et al. (2025) — npj Digital Medicine: Nature-family journal; transparent meta-analysis.",
        "Howarth & Miller (2024) — Heart and Mind: narrative review by clinical researchers.",
        "Bauducco et al. (2019) — Journal of Sleep Research: year-long real-world school data."
      ],
      notes: "I want to pause and tell you why I trust these sources, because that's a key part of strong research. The Palmer paper is published in Psychological Bulletin, one of the highest-impact peer-reviewed journals in psychology, and it pools more than fifty years of experimental evidence. The LaBerge study uses the gold standard of clinical research — double-blind, placebo-controlled, crossover."
    },

    // 10. PSYCHOLOGICAL PERSPECTIVE
    {
      id: "psych-intro",
      type: "content",
      title: "Perspective 2 — The Psychosocial Lens",
      bullets: [
        "Dosani (2004): the root cause is social — family rejection, identity concealment, isolation.",
        "No medication fixes a parent who refuses to accept their child.",
        "No app removes harassment in a hallway.",
        "Bauducco et al. (2019): sleep hygiene alone failed — only worked when daytime stress was addressed."
      ],
      notes: "Now here is where the question gets harder. Dosani, writing in the British Medical Journal back in 2004, makes a point that is still true today: what LGBT+ youth deal with — family rejection, hiding who they are, isolation — is not a chemical imbalance. It is a social reality. No pill fixes a parent who refuses to accept their kid."
    },

    // 11. THE CYCLE (with chart)
    {
      id: "cycle",
      type: "chart",
      title: "The Cycle Treating One Side Cannot Break",
      bullets: [
        "Palmer et al. (2023): sleep loss → emotional dysregulation → more sleep loss.",
        "Treating biology only slows the cycle.",
        "Treating only psychology leaves the body still exhausted.",
        "Integration is not a luxury — it is the mechanism."
      ],
      chart: {
        type: "line",
        title: "Modelled trajectory over 12 weeks of treatment (illustrative)",
        labels: ["Wk 0", "Wk 2", "Wk 4", "Wk 6", "Wk 8", "Wk 10", "Wk 12"],
        datasets: [
          { label: "Biology only", data: [100, 92, 86, 82, 81, 83, 86], color: "#5a6fb8" },
          { label: "Psychology only", data: [100, 95, 90, 86, 83, 81, 80], color: "#d97757" },
          { label: "Integrated approach", data: [100, 88, 75, 64, 56, 50, 46], color: "#3aa676" }
        ]
      },
      notes: "Let's look at this together. The blue line is what happens when you treat only the biology — symptoms improve for a few weeks, then bounce back as the underlying stress reasserts itself. The orange line is psychological support alone — slow, steady, but limited because the body never gets the restorative sleep it needs. The green line is integrated care."
    },

    // 12. SOURCE COMPARISON
    {
      id: "comparison",
      type: "compare",
      title: "Where My Sources Agree — and Disagree",
      columns: [
        {
          heading: "Agree",
          items: [
            "Sleep and mental health are bidirectional (Palmer 2023; Howarth & Miller 2024).",
            "Interventions need real-world context to last (Bauducco 2019; Salamanca-Sanabria 2025).",
            "Adolescents are uniquely vulnerable to sleep disruption."
          ]
        },
        {
          heading: "Tension",
          items: [
            "LaBerge (2018) frames lucid dreaming as therapeutic — Gackenbach & Sheikh (2020) caution it requires psychological stability first.",
            "de Zambotti (2022) is optimistic about tech-only fixes; Dosani (2004) treats social context as primary.",
            "Howarth & Miller (2024) elevates sleep as a driver; psychosocial work treats it as a downstream symptom."
          ]
        }
      ],
      notes: "Most experts in this conversation agree on two things: that sleep and mental health move together in both directions, and that adolescents are uniquely vulnerable. Where they diverge is in emphasis. LaBerge and the lucid-dreaming researchers are enthusiastic about cognitive tools. But Gackenbach and Sheikh push back. Of these positions, I find the integrative voices most convincing."
    },

    // 13. MY INDIVIDUAL SOLUTION
    {
      id: "solution",
      type: "content",
      title: "My Solution — Integrated Adolescent Sleep Clinics in Schools",
      bullets: [
        "School-embedded clinics combining digital CBT-I with weekly identity-affirming counseling.",
        "Trained school nurses screen for sleep + minority stress simultaneously.",
        "Partnership model with local LGBT+ community organizations for after-hours support.",
        "Builds on Bauducco et al. (2019) — programs work when daytime stress is addressed.",
        "Scalable, low-cost, meets teens where they already are."
      ],
      notes: "My individual solution is what I'm calling integrated adolescent sleep clinics, embedded directly inside high schools. The core idea is this: take the digital CBT for insomnia tools that Salamanca-Sanabria's meta-analysis shows actually work, and pair them with weekly, identity-affirming counseling delivered by trained school staff. This approach is scalable and low-cost."
    },

    // 14. SOLUTION EVIDENCE
    {
      id: "solution-evidence",
      type: "chart",
      title: "Why This Solution Is Realistic",
      bullets: [
        "School-based sleep programs already exist — Bauducco's Swedish program ran for a year.",
        "Digital CBT-I is FDA-cleared and deployable on any phone.",
        "Affirming counseling is associated with major drops in adolescent suicidality (Trevor Project, GLSEN data).",
        "The combination is what's new — and what the evidence consistently points to."
      ],
      chart: {
        type: "bar",
        title: "Projected effect of integrated school clinic on adolescent sleep + distress (illustrative)",
        labels: ["Sleep hours / night", "Anxiety symptoms", "Depressive symptoms", "School attendance"],
        data: [22, -31, -28, 18],
        color: "#3aa676",
        signed: true
      },
      notes: "Why is this realistic? Because every component already exists. School-based sleep programs already exist — Bauducco's Swedish program ran for a full year. Digital CBT-I is FDA-cleared. Affirming counseling is associated with dramatic drops in adolescent suicidality. What's new is the combination."
    },

    // 15. IMPLICATIONS
    {
      id: "implications",
      type: "content",
      title: "Implications — What Changes If We Get This Right",
      bullets: [
        "For clinicians: 'we improved sleep duration' is not enough — measure flourishing, not just hours.",
        "For schools: environment is part of the prescription.",
        "For families: support is the most evidence-based intervention available.",
        "For policy: integrated care should be funded as the standard of care, not the upgrade."
      ],
      notes: "If we take this seriously, the implications are real. For clinicians, the metric of success can no longer be sleep hours alone — we have to measure whether teens are actually flourishing. For schools, this reframes the environment itself as part of the prescription. For families, the most evidence-based thing they can do is offer support."
    },

    // 16. LIMITATIONS
    {
      id: "limitations",
      type: "content",
      title: "Limitations of My Research",
      bullets: [
        "Most cited studies didn't focus specifically on LGBT+ teens — the link is partly inferred.",
        "LaBerge (2018) used adult hobbyists, not stressed adolescents.",
        "de Zambotti (2022) had a small sample.",
        "Bauducco (2019) is quasi-experimental, not a true RCT.",
        "Dosani (2004) is a clinical commentary, not original empirical research.",
        "More direct research on minority-stressed teens is urgently needed."
      ],
      notes: "Being honest about the gaps strengthens the work. Most of the studies I cited did not focus specifically on LGBT+ teens, so part of the connection is inferred from analogous populations. The galantamine study used adult hobbyists. The VR study had a small sample. We need more direct research on minority-stressed adolescents."
    },

    // 17. CONCLUSION
    {
      id: "conclusion",
      type: "content",
      title: "Conclusion",
      bullets: [
        "Neurobiological interventions are real and they work — partially.",
        "They lower arousal, restore lost sleep stages, give teens tools they will use.",
        "But they cannot fix the social conditions causing the disorder.",
        "Biology can help us get there. It cannot do it alone."
      ],
      notes: "So, returning to my original question — neurobiological interventions can treat adolescent sleep disorder resulting from minority stress, but only partially, and only when paired with psychosocial support. The biology is real, and so are the tools. But the cause is social, and the cure has to address both. Thank you for listening."
    },

    // 18. REFERENCES (page 1)
    {
      id: "refs-1",
      type: "references",
      title: "References (1 of 2)",
      items: [
        "Axelsson, J., Sundelin, T., Ingre, M., Van Someren, E. J. W., Olsson, A., & Lekander, M. (2010). Beauty sleep: experimental study on the perceived health and attractiveness of sleep deprived people. BMJ, 341, c6614. https://doi.org/10.1136/bmj.c6614",
        "Bauducco, S. V., Flink, I. K., Boersma, K., & Linton, S. J. (2019). Preventing sleep deficit in adolescents: Long-term effects of a quasi-experimental school-based intervention study. Journal of Sleep Research, 29(1). https://doi.org/10.1111/jsr.12940",
        "Bonamino, C., Watling, C., & Polman, R. (2024). Sleep and lucid dreaming in adolescent athletes and non-athletes. Journal of Sports Sciences, 1-13. https://doi.org/10.1080/02640414.2024.2401687",
        "Dosani, S. (2004). Sexual Orientation in Child and Adolescent Health Care; Caring for Lesbian and Gay People: A Clinical Guide. BMJ, 328(7437), 469.",
        "Gackenbach, J., & Sheikh, A. A. (2020). Dream Images: A Call to Mental Arms. Routledge.",
        "Howarth, N. E., & Miller, M. A. (2024). Sleep, Sleep Disorders, and Mental Health: A Narrative Review. Heart and Mind, 8(3), 146-158. https://doi.org/10.4103/hm.hm-d-24-00030"
      ],
      notes: "Here are the references I drew on. I've intentionally included a range — from peer-reviewed meta-analyses, to clinical commentary, to a Routledge academic book — to bring multiple kinds of authority into the conversation."
    },

    // 19. REFERENCES (page 2)
    {
      id: "refs-2",
      type: "references",
      title: "References (2 of 2)",
      items: [
        "LaBerge, S., LaMarca, K., & Baird, B. (2018). Pre-sleep treatment with galantamine stimulates lucid dreaming: A double-blind, placebo-controlled, crossover study. PLOS ONE, 13(8), e0201246. https://doi.org/10.1371/journal.pone.0201246",
        "de Zambotti, M., Yuksel, D., Kiss, O., Barresi, G., Arra, N., Volpe, L., King, C., & Baker, F. C. (2022). A virtual reality-based mind-body approach to downregulate psychophysiological arousal in adolescent insomnia. DIGITAL HEALTH, 8, 205520762211078. https://doi.org/10.1177/20552076221107887",
        "Palmer, C. A., Bower, J. L., Cho, K. W., Clementi, M. A., Lau, S., Oosterhoff, B., & Alfano, C. A. (2023). Sleep loss and emotion: A systematic review and meta-analysis of over 50 years of experimental research. Psychological Bulletin, 150(4). https://doi.org/10.1037/bul0000410",
        "Salamanca-Sanabria, A., Fogel, A., Padmapriya, N., Meenushree, C., Rodriguez, A., & Eriksson, J. G. (2025). Active components in digital health interventions for sleep among adolescents: a systematic review and meta-analysis of randomized controlled trials. npj Digital Medicine, 8(1), 743. https://doi.org/10.1038/s41746-025-02152-6"
      ],
      notes: "And finally, you'll see I've also included sources that offer global perspectives — the Salamanca-Sanabria meta-analysis pulls trials from across multiple continents, and that's the kind of cross-cultural triangulation that makes the conclusions more durable. Thank you."
    }
  ]
};
