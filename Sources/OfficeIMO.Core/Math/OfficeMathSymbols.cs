namespace OfficeIMO.Drawing;

/// <summary>How a mathematical symbol behaves beside its neighbors.</summary>
internal enum OfficeMathSymbolClass {
    /// <summary>A letter or another sign that stands for a value; letters are slanted.</summary>
    Ordinary,
    /// <summary>An ordinary letter that stands upright.</summary>
    Upright,
    Binary,
    Relation,
    /// <summary>A large operator such as a sum or an integral.</summary>
    Large,
    Opening,
    Closing,
    /// <summary>A delimiter that opens and closes alike, such as a vertical bar.</summary>
    Fence,
    Punctuation
}

/// <summary>The symbols the shared math engine knows by their TeX command.</summary>
internal static class OfficeMathSymbols {
    private static readonly Dictionary<string, (string Value, OfficeMathSymbolClass Class)> Commands =
        new Dictionary<string, (string Value, OfficeMathSymbolClass Class)>(StringComparer.Ordinal);
    private static readonly Dictionary<string, (string Command, OfficeMathSymbolClass Class)> Values =
        new Dictionary<string, (string Command, OfficeMathSymbolClass Class)>(StringComparer.Ordinal);

    // Each list alternates a command and its character. Where a character has several commands, the first one is written back.
    static OfficeMathSymbols() {
        Add(OfficeMathSymbolClass.Ordinary,
            "alpha α beta β gamma γ delta δ epsilon ϵ varepsilon ε zeta ζ eta η theta θ vartheta ϑ iota ι kappa κ varkappa ϰ lambda λ " +
            "mu μ nu ν xi ξ omicron ο pi π varpi ϖ rho ρ varrho ϱ sigma σ varsigma ς tau τ upsilon υ phi ϕ varphi φ chi χ psi ψ omega ω " +
            "digamma ϝ partial ∂ imath ı jmath ȷ");
        Add(OfficeMathSymbolClass.Upright,
            "Gamma Γ Delta Δ Theta Θ Lambda Λ Xi Ξ Pi Π Sigma Σ Upsilon Υ Phi Φ Psi Ψ Omega Ω nabla ∇");
        Add(OfficeMathSymbolClass.Ordinary,
            "aleph ℵ beth ℶ gimel ℷ daleth ℸ hbar ℏ hslash ℏ ell ℓ wp ℘ Re ℜ Im ℑ mho ℧ Finv Ⅎ eth ð " +
            "infty ∞ forall ∀ exists ∃ nexists ∄ emptyset ∅ varnothing ∅ complement ∁ angle ∠ measuredangle ∡ sphericalangle ∢ " +
            "top ⊤ bot ⊥ neg ¬ lnot ¬ surd √ backprime ‵ ldots … dots … dotsc … dotso … mathellipsis … cdots ⋯ dotsb ⋯ dotsm ⋯ dotsi ⋯ vdots ⋮ ddots ⋱ " +
            "square □ Box □ blacksquare ■ Diamond ◇ lozenge ◊ blacklozenge ⧫ triangle △ blacktriangle ▲ triangledown ▽ blacktriangledown ▼ bigstar ★ " +
            "clubsuit ♣ diamondsuit ♢ heartsuit ♡ spadesuit ♠ flat ♭ natural ♮ sharp ♯ checkmark ✓ degree ° maltese ✠ " +
            "circledR ® copyright © pounds £ yen ¥ S § P ¶ dag † ddag ‡ diagup ╱ diagdown ╲");
        Add(OfficeMathSymbolClass.Binary,
            "pm ± mp ∓ times × div ÷ ast ∗ star ⋆ circ ∘ bullet • cdot ⋅ centerdot ⋅ cap ∩ cup ∪ uplus ⊎ sqcap ⊓ sqcup ⊔ vee ∨ lor ∨ wedge ∧ land ∧ " +
            "setminus ∖ smallsetminus ∖ wr ≀ diamond ⋄ bigtriangleup △ bigtriangledown ▽ triangleleft ◃ triangleright ▹ lhd ⊲ rhd ⊳ unlhd ⊴ unrhd ⊵ " +
            "oplus ⊕ ominus ⊖ otimes ⊗ oslash ⊘ odot ⊙ bigcirc ◯ dagger † ddagger ‡ amalg ⨿ ltimes ⋉ rtimes ⋊ circledast ⊛ circledcirc ⊚ circleddash ⊝ " +
            "boxplus ⊞ boxminus ⊟ boxtimes ⊠ boxdot ⊡ dotplus ∔ divideontimes ⋇ Cup ⋓ Cap ⋒ veebar ⊻ barwedge ⊼ curlywedge ⋏ curlyvee ⋎ " +
            "leftthreetimes ⋋ rightthreetimes ⋌ intercal ⊺");
        Add(OfficeMathSymbolClass.Relation,
            "le ≤ leq ≤ ge ≥ geq ≥ ne ≠ neq ≠ lt < gt > equiv ≡ sim ∼ thicksim ∼ simeq ≃ approx ≈ thickapprox ≈ approxeq ≊ cong ≅ ncong ≇ nsim ≁ " +
            "propto ∝ varpropto ∝ in ∈ ni ∋ owns ∋ notin ∉ subset ⊂ supset ⊃ subseteq ⊆ supseteq ⊇ subsetneq ⊊ supsetneq ⊋ nsubseteq ⊈ nsupseteq ⊉ " +
            "sqsubset ⊏ sqsupset ⊐ sqsubseteq ⊑ sqsupseteq ⊒ Subset ⋐ Supset ⋑ prec ≺ succ ≻ preceq ⪯ succeq ⪰ preccurlyeq ≼ succcurlyeq ≽ " +
            "nprec ⊀ nsucc ⊁ ll ≪ gg ≫ lll ⋘ ggg ⋙ leqslant ⩽ geqslant ⩾ leqq ≦ geqq ≧ lneq ⪇ gneq ⪈ lneqq ≨ gneqq ≩ nless ≮ ngtr ≯ nleq ≰ ngeq ≱ " +
            "lesssim ≲ gtrsim ≳ lessgtr ≶ gtrless ≷ lessapprox ⪅ gtrapprox ⪆ mid ∣ nmid ∤ parallel ∥ nparallel ∦ perp ⟂ vdash ⊢ dashv ⊣ models ⊨ vDash ⊨ " +
            "Vdash ⊩ Vvdash ⊪ nvdash ⊬ nvDash ⊭ asymp ≍ doteq ≐ doteqdot ≑ Doteq ≑ triangleq ≜ coloneqq ≔ coloneq ≔ eqqcolon ≕ circeq ≗ bumpeq ≏ Bumpeq ≎ " +
            "eqsim ≂ backsim ∽ backsimeq ⋍ smile ⌣ frown ⌢ bowtie ⋈ Join ⋈ therefore ∴ because ∵ between ≬ pitchfork ⋔ " +
            "vartriangleleft ⊲ vartriangleright ⊳ trianglelefteq ⊴ trianglerighteq ⊵ " +
            "to → rightarrow → gets ← leftarrow ← leftrightarrow ↔ Rightarrow ⇒ Leftarrow ⇐ Leftrightarrow ⇔ longrightarrow ⟶ longleftarrow ⟵ " +
            "longleftrightarrow ⟷ implies ⟹ Longrightarrow ⟹ impliedby ⟸ Longleftarrow ⟸ iff ⟺ Longleftrightarrow ⟺ mapsto ↦ longmapsto ⟼ " +
            "hookrightarrow ↪ hookleftarrow ↩ uparrow ↑ downarrow ↓ updownarrow ↕ Uparrow ⇑ Downarrow ⇓ Updownarrow ⇕ nearrow ↗ searrow ↘ swarrow ↙ " +
            "nwarrow ↖ rightharpoonup ⇀ rightharpoondown ⇁ leftharpoonup ↼ leftharpoondown ↽ rightleftharpoons ⇌ leftrightharpoons ⇋ " +
            "rightrightarrows ⇉ leftleftarrows ⇇ rightleftarrows ⇄ leftrightarrows ⇆ upuparrows ⇈ downdownarrows ⇊ twoheadrightarrow ↠ " +
            "twoheadleftarrow ↞ rightarrowtail ↣ leftarrowtail ↢ dashrightarrow ⇢ dashleftarrow ⇠ rightsquigarrow ⇝ leadsto ⇝ curvearrowright ↷ " +
            "curvearrowleft ↶ circlearrowright ↻ circlearrowleft ↺ nrightarrow ↛ nleftarrow ↚ nleftrightarrow ↮ nRightarrow ⇏ nLeftarrow ⇍ " +
            "nLeftrightarrow ⇎ multimap ⊸ Lsh ↰ Rsh ↱ upharpoonright ↾ restriction ↾ upharpoonleft ↿ downharpoonright ⇂ downharpoonleft ⇃");
        Add(OfficeMathSymbolClass.Large,
            "sum ∑ prod ∏ coprod ∐ int ∫ iint ∬ iiint ∭ iiiint ⨌ oint ∮ oiint ∯ oiiint ∰ bigcap ⋂ bigcup ⋃ bigvee ⋁ bigwedge ⋀ " +
            "bigoplus ⨁ bigotimes ⨂ bigodot ⨀ biguplus ⨄ bigsqcup ⨆");
        Add(OfficeMathSymbolClass.Opening, "lbrace { langle ⟨ lfloor ⌊ lceil ⌈ lgroup ⟮ llbracket ⟦ ulcorner ⌜ llcorner ⌞ lbrack [");
        Add(OfficeMathSymbolClass.Closing, "rbrace } rangle ⟩ rfloor ⌋ rceil ⌉ rgroup ⟯ rrbracket ⟧ urcorner ⌝ lrcorner ⌟ rbrack ] prime ′");
        Add(OfficeMathSymbolClass.Fence, "Vert ‖ lVert ‖ rVert ‖ vert | lvert | rvert |");
        Add(OfficeMathSymbolClass.Punctuation, "colon :");
        foreach ((string value, OfficeMathSymbolClass kind) in new[] {
            ("+", OfficeMathSymbolClass.Binary), ("-", OfficeMathSymbolClass.Binary), ("−", OfficeMathSymbolClass.Binary), ("*", OfficeMathSymbolClass.Binary),
            ("=", OfficeMathSymbolClass.Relation), ("(", OfficeMathSymbolClass.Opening), (")", OfficeMathSymbolClass.Closing),
            (",", OfficeMathSymbolClass.Punctuation), (";", OfficeMathSymbolClass.Punctuation),
            ("!", OfficeMathSymbolClass.Closing), ("?", OfficeMathSymbolClass.Closing), ("/", OfficeMathSymbolClass.Ordinary)
        }) Values[value] = (string.Empty, kind);
    }

    /// <summary>The character of a TeX command written without its backslash.</summary>
    internal static bool TryGetCommand(string command, out string value, out OfficeMathSymbolClass kind) {
        bool found = Commands.TryGetValue(command, out (string Value, OfficeMathSymbolClass Class) symbol);
        (value, kind) = symbol;
        return found;
    }

    /// <summary>The class of a character, and its TeX command when it has one.</summary>
    internal static bool TryGetValue(string? value, out string command, out OfficeMathSymbolClass kind) {
        (command, kind) = (string.Empty, OfficeMathSymbolClass.Ordinary);
        if (value == null || !Values.TryGetValue(value, out (string Command, OfficeMathSymbolClass Class) symbol)) return false;
        (command, kind) = symbol;
        return true;
    }

    internal static bool IsLargeOperator(string? value) => TryGetValue(value, out _, out OfficeMathSymbolClass kind) && kind == OfficeMathSymbolClass.Large;

    /// <summary>Whether the operator is an integral, whose limits stand beside it by default.</summary>
    internal static bool IsIntegral(string? value) => value is { Length: 1 } && (value[0] is >= '∫' and <= '∳' or '⨌');

    /// <summary>The negated form of a relation, or null when Unicode has none.</summary>
    internal static string? Negate(string value) {
        const string Pairs = "=≠∈∉∋∌⊂⊄⊃⊅⊆⊈⊇⊉∣∤|∤∥∦≡≢∼≁≃≄≅≇≈≉<≮>≯≤≰≥≱∃∄→↛←↚↔↮⇒⇏⇐⇍⇔⇎≺⊀≻⊁⊢⊬⊨⊭⊑⋢⊒⋣";
        for (int index = 0; index < Pairs.Length; index += 2) {
            if (value.Length == 1 && value[0] == Pairs[index]) return Pairs[index + 1].ToString();
        }
        return null;
    }

    private static void Add(OfficeMathSymbolClass kind, string list) {
        string[] parts = list.Split(' ');
        for (int index = 0; index < parts.Length; index += 2) {
            string command = parts[index], value = parts[index + 1];
            Commands[command] = (value, kind);
            if (!Values.ContainsKey(value)) Values[value] = (command, kind);
        }
    }
}
