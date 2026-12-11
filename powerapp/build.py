"""Builds the Chat & Polls Power App screens as Power Apps source YAML (pa.yaml v3).

    python3 powerapp/build.py

Writes:
    powerapp/src/App.pa.yaml            App properties (Formulas, OnStart, StartScreen)
    powerapp/src/<screen>.pa.yaml       one full screen each, for pac canvas pack
    powerapp/paste/<screen>.yaml        the screen's controls only, for Paste code in Studio

Every screen is one root container, so a screen can be pasted in one go.
Data comes from the SharePoint lists named in README.md, loaded into collections
in App.OnStart. Rename list or column names here, then rebuild.
"""
import os
import yaml

HERE = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------- YAML output
class Lit(str):
    pass


def _str(dumper, s):
    if "\n" in s:
        return dumper.represent_scalar("tag:yaml.org,2002:str", s, style="|")
    return dumper.represent_scalar("tag:yaml.org,2002:str", s)


yaml.add_representer(str, _str)
yaml.add_representer(Lit, _str)


def dump(obj):
    return yaml.dump(obj, sort_keys=False, allow_unicode=True, width=4096, default_flow_style=False)


def f(v):
    """A property formula. Python bool/number become Power Fx literals."""
    if isinstance(v, bool):
        return "=" + ("true" if v else "false")
    if isinstance(v, (int, float)):
        return "=" + str(v)
    v = str(v).strip("\n")
    return "=" + v


PREFIXES = ("chat", "ret", "out", "rol", "adm")


def ctl(name, control, props, children=None, variant=None):
    # screen prefix + camel-case name: chat + conCard -> chatConCard
    for pre in PREFIXES:
        if name.startswith(pre) and len(name) > len(pre) and name[len(pre)].islower():
            name = pre + name[len(pre)].upper() + name[len(pre) + 1:]
            break
    body = {"Control": control}
    if variant:
        body["Variant"] = variant
    body["Properties"] = {k: f(v) for k, v in props.items() if v is not None}
    if children is not None:
        body["Children"] = children
    return {name: body}


# ---------------------------------------------------------------- control helpers
V_CONTAINER = "GroupContainer@1.3.0"
V_LABEL = "Label@2.5.1"
V_BUTTON = "Classic/Button@2.2.0"
V_ICON = "Classic/Icon@2.5.0"
V_GALLERY = "Gallery@2.15.0"
V_GALLERY_VARIANT = "BrowseLayout_Vertical_TwoTextOneImageVariant_ver5.0"
V_RECT = "Rectangle@2.3.0"
V_TEXTINPUT = "Classic/TextInput@2.3.2"

FONT = "Font.'Segoe UI'"


def q(s):
    """Power Fx string literal."""
    return '"' + s.replace('"', '""') + '"'


def radius(r):
    return {"RadiusTopLeft": r, "RadiusTopRight": r, "RadiusBottomLeft": r, "RadiusBottomRight": r}


def pad(t, r=None, b=None, l=None):
    r = t if r is None else r
    b = t if b is None else b
    l = r if l is None else l
    return {"PaddingTop": t, "PaddingRight": r, "PaddingBottom": b, "PaddingLeft": l}


def box(name, children, direction="Vertical", gap=0, fill="Transparent", **props):
    p = {
        "LayoutDirection": f"LayoutDirection.{direction}",
        "LayoutGap": gap,
        "LayoutAlignItems": "LayoutAlignItems.Stretch",
        "Fill": fill if fill.startswith(("clr", "RGBA", "If", "Color", "Switch")) else f"Color.{fill}",
        "DropShadow": "DropShadow.None",
        "BorderThickness": 0,
        **pad(0),
    }
    p.update(props)
    return ctl(name, V_CONTAINER, p, children, variant="AutoLayout")


def lbl(name, text, size=11, color="clrText", weight="FontWeight.Normal", height=None, **props):
    p = {
        "Text": text,
        "Font": FONT,
        "Size": size,
        "Color": color,
        "FontWeight": weight,
        "Wrap": True,
        **pad(0),
    }
    if height is not None:
        p["Height"] = height
    p.update(props)
    for k in ("RadiusTopLeft", "RadiusTopRight", "RadiusBottomLeft", "RadiusBottomRight"):
        p.pop(k, None)
    return ctl(name, V_LABEL, p)


def pill(name, text, fill, color, width, height=20, size=7.5, r=None, **props):
    """Rounded label: classic labels have no corner radius, so the colour sits on a container."""
    return box(name, [
        lbl(f"{name}Text", text, size=size, color=color, weight="FontWeight.Bold", Align="Align.Center",
            Height=height, Wrap=False),
    ], fill=fill, Width=width, Height=height, LayoutJustifyContent="LayoutJustifyContent.Center",
        **radius(height / 2 if r is None else r), **props)


def btn(name, text, on_select, fill="clrArmy", color="Color.White", border="clrArmy", height=44, r=10, size=11, **props):
    p = {
        "Text": text,
        "OnSelect": on_select,
        "Font": FONT,
        "Size": size,
        "FontWeight": "FontWeight.Semibold",
        "Fill": fill,
        "Color": color,
        "BorderColor": border,
        "BorderThickness": 1,
        "HoverFill": f"ColorFade({fill}, -10%)" if not fill.startswith("Color.Transparent") else "clrHair",
        "HoverColor": color,
        "HoverBorderColor": border,
        "PressedFill": f"ColorFade({fill}, -20%)" if not fill.startswith("Color.Transparent") else "clrTint",
        "PressedColor": color,
        "PressedBorderColor": border,
        "FocusedBorderColor": "clrArmy",
        "FocusedBorderThickness": 3,
        "Height": height,
        **radius(r),
        **pad(0, 12),
    }
    p.update(props)
    return ctl(name, V_BUTTON, p)


def icon(name, ic, color="clrArmy", size=44, on_select=None, tooltip=None, padding=11, **props):
    p = {
        "Icon": ic if "(" in ic else f"Icon.{ic}",
        "Color": color,
        "Height": size,
        "Width": size,
        "OnSelect": on_select,
        "Tooltip": q(tooltip) if tooltip else None,
        "AccessibleLabel": q(tooltip) if tooltip else None,
        **pad(padding),
    }
    p.update(props)
    for k in ("RadiusTopLeft", "RadiusTopRight", "RadiusBottomLeft", "RadiusBottomRight"):
        p.pop(k, None)
    return ctl(name, V_ICON, p)


def rect(name, fill, **props):
    p = {"Fill": fill, "BorderThickness": 0}
    p.update(props)
    return ctl(name, V_RECT, p)


def gal(name, items, template_size, children, wrap=1, **props):
    p = {
        "Items": items,
        "TemplateSize": template_size,
        "TemplatePadding": 0,
        "WrapCount": wrap,
        "ShowScrollbar": False,
        "Fill": "Color.Transparent",
        "BorderThickness": 0,
    }
    p.update(props)
    return ctl(name, V_GALLERY, p, children, variant=V_GALLERY_VARIANT)


def tin(name, hint, **props):
    p = {
        "HintText": q(hint),
        "Default": q(""),
        "Font": FONT,
        "Size": 11,
        "Color": "clrText",
        "Fill": "ColorValue(\"#F8F9F5\")",
        "BorderColor": "clrLine2",
        "BorderThickness": 1,
        "FocusedBorderColor": "clrArmy",
        "FocusedBorderThickness": 2,
        "Height": 44,
        **radius(10),
        **pad(0, 14),
    }
    p.update(props)
    return ctl(name, V_TEXTINPUT, p)


# ---------------------------------------------------------------- shared formulas
IS_CLOSED = "({r}.Status.Value = \"Locked\" || {r}.ClosesAt < Now())"
MY_RESP = "LookUp(colResponses, ReturnID = {r}.ID && MemberID = gblMe.ID)"
SECT_OWES = ("CountRows(Filter(colMembers As m, m.Section.Value = gblMe.Section.Value && "
             "IsBlank(LookUp(colResponses, ReturnID = {r}.ID && MemberID = m.ID)))) > 0")
TODO = (
    "Filter(colReturns As r, !" + IS_CLOSED.format(r="r") + " && (IsBlank(" + MY_RESP.format(r="r") + ") || "
    "(gblMe.Role.Value = \"Section comd\" && r.ClosesAt < DateAdd(Now(), 3, TimeUnit.Days) && "
    + SECT_OWES.format(r="r") + ")))"
)
DUE = (
    "If(" + IS_CLOSED.format(r="{r}") + ", If({r}.Status.Value = \"Locked\", \"Roll-up ready\", \"Closed\"), "
    "DateDiff(Now(), {r}.ClosesAt, TimeUnit.Days) <= 3, \"Closes \" & Text({r}.ClosesAt, \"ddd hh:mm\"), "
    "\"Closes \" & Text({r}.ClosesAt, \"d mmm\"))"
)
URGENT = "(!" + IS_CLOSED.format(r="{r}") + " && {r}.ClosesAt < DateAdd(Now(), 3, TimeUnit.Days))"
STRENGTH = "CountRows(colMembers)"
ANSWERED = "CountRows(Filter(colResponses, ReturnID = {r}.ID))"


# ---------------------------------------------------------------- shared pieces
def header(p, title, subtitle=None, back=None, right=None, big=False):
    """Field-green bar with the maroon rule underneath, as on the landing page."""
    row = []
    if back:
        row.append(icon(f"{p}icoBack", "ChevronLeft", color="clrSoft", on_select=back, tooltip="Back", padding=12))
    texts = [lbl(f"{p}lblTitle", title, size=17 if big else 13, color="Color.White", weight="FontWeight.Bold",
                 AutoHeight=True, Wrap=False)]
    if subtitle:
        texts.append(lbl(f"{p}lblSub", subtitle, size=9, color="clrSoft", AutoHeight=True, Wrap=False))
    row.append(box(f"{p}conHeadText", texts, FillPortions=1, LayoutJustifyContent="LayoutJustifyContent.Center"))
    if right:
        row += right
    return box(f"{p}conHead", [
        box(f"{p}conHeadRow", row, direction="Horizontal", gap=8, Height=64,
            LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 16, 0, 8 if back else 16)),
        rect(f"{p}rctRule", "clrMaroon", Height=4),
    ], fill="clrArmy", Height=68)


def nav(p, active):
    """Bottom tabs on a phone, side rail at 900 px and wider. Admin only for admins."""
    items = [
        ("Chat", "Message", "Navigate(scrChat, ScreenTransition.None)", "true", None),
        ("Returns", "DockCheckProperties", "Navigate(scrReturns, ScreenTransition.None)", "true", "CountRows(" + TODO + ")"),
        ("Admin", "Settings", "Navigate(scrAdmin, ScreenTransition.None)", "gblMe.Role.Value = \"Admin\"", None),
    ]
    bottom, side = [], []
    for label, ic, go, visible, badge in items:
        on = label == active
        col = "clrArmy" if on else "clrMuted"
        kids = [
            icon(f"{p}icoNav{label}", ic, color=col, size=30, padding=4, on_select=go, AlignInContainer="AlignInContainer.Center"),
            lbl(f"{p}lblNav{label}", q(label), size=8.5, color=col, weight="FontWeight.Bold" if on else "FontWeight.Normal",
                Align="Align.Center", Height=18, OnSelect=go),
        ]
        if badge:
            kids.append(pill(f"{p}conNavBadge", badge, "clrBadge", "Color.White", 26, height=16,
                             Visible=badge + " > 0", AlignInContainer="AlignInContainer.Center"))
        bottom.append(box(f"{p}conNav{label}", kids, gap=0, FillPortions=1, Visible=visible,
                          LayoutJustifyContent="LayoutJustifyContent.Center", **pad(6, 0)))
        side_kids = [
            icon(f"{p}icoSide{label}", ic, color="Color.White" if on else "clrSoft", size=40, padding=9, on_select=go),
            lbl(f"{p}lblSide{label}", q(label), size=11, color="Color.White" if on else "clrSoft",
                weight="FontWeight.Bold" if on else "FontWeight.Normal", FillPortions=1, OnSelect=go,
                VerticalAlign="VerticalAlign.Middle"),
        ]
        if badge:
            side_kids.append(pill(f"{p}conSideBadge", badge, "clrBadge", "Color.White", 28, size=8,
                                  Visible=badge + " > 0", AlignInContainer="AlignInContainer.Center"))
        side.append(box(f"{p}conSide{label}", side_kids, direction="Horizontal", gap=6, Height=46, Visible=visible,
                        fill="If(" + str(on).lower() + ", RGBA(212, 221, 183, 0.14), Color.Transparent)",
                        LayoutAlignItems="LayoutAlignItems.Center", **radius(8), **pad(0, 8)))
    side_head = box(f"{p}conBrand", [
        lbl(f"{p}lblBrandUnit", q("CANADIAN ARMY RESERVE"), size=7.5, color="clrLight", weight="FontWeight.Bold", AutoHeight=True),
        lbl(f"{p}lblBrandName", q("FORESTER READY"), size=16, color="Color.White", weight="FontWeight.Bold", AutoHeight=True),
        lbl(f"{p}lblBrandSub", q("Chat & Polls"), size=9, color="clrSoft", AutoHeight=True),
    ], gap=4, Height=110, **pad(24, 10, 0, 10))
    return (
        box(f"{p}conNavSide", [side_head] + side, gap=4, fill="clrDeep", Width=232, Visible="nfWide", **pad(0, 12, 20, 12)),
        box(f"{p}conNavBottom", [
            rect(f"{p}rctNavLine", "clrLine", Height=1),
            box(f"{p}conNavTabs", bottom, direction="Horizontal", fill="White", Height=64),
        ], fill="White", Height=65, Visible="!nfWide"),
    )


def screen_root(p, active, body):
    side, bottom = nav(p, active)
    main = box(f"{p}conMain", body, fill="clrPage", FillPortions=1)
    return box(f"{p}conRoot", [side, main, bottom], fill="clrPage",
               LayoutDirection="If(nfWide, LayoutDirection.Horizontal, LayoutDirection.Vertical)",
               X=0, Y=0, Width="Parent.Width", Height="Parent.Height")


def tag(name, text, locked="false", **props):
    return pill(name, text, f"If({locked}, clrLocked, clrTint)", f"If({locked}, clrStrong, clrArmy)", 82, **props)


def bar(name, pct_formula, locked="false", height=6, **props):
    """Progress track: rail with a fill whose width is a share of the rail's width."""
    return box(name, [
        rect(f"{name}Fill", f"If({locked}, ColorValue(\"#7A8270\"), clrArmy)", Height=height,
             Width=f"Max(0, Parent.Width * Min(1, {pct_formula}))", AlignInContainer="AlignInContainer.Start"),
    ], fill="clrHair", Height=height, **radius(height / 2), **props)


def card(name, children, **props):
    return box(name, children, fill="White", BorderColor="clrLine", BorderThickness=1, **radius(14), **props)


def overlay(name, visible, sheet_children, title, height):
    """Modal sheet: dimmed backdrop, white card centred (wide) or along the bottom (phone)."""
    return box(name, [
        box(f"{name}Spacer", [], FillPortions=1),
        box(f"{name}Sheet", [
            lbl(f"{name}Title", title, size=14, weight="FontWeight.Bold", Height=28, Wrap=False),
        ] + sheet_children, gap=12, fill="White", **radius(16), **pad(18, 16, 22, 16),
            AlignInContainer="If(nfWide, AlignInContainer.Center, AlignInContainer.Stretch)",
            Width="Min(520, Parent.Width)", Height=height),
        box(f"{name}Spacer2", [], FillPortions="If(nfWide, 1, 0)"),
    ], fill="RGBA(18, 39, 27, 0.55)", X=0, Y=0, Width="Parent.Width", Height="Parent.Height", Visible=visible)


# ---------------------------------------------------------------- the return card (chat)
def return_card(p):
    r = "gblReturn"
    closed = IS_CLOSED.format(r=r)
    opt_count = "CountRows(Filter(colResponses, ReturnID = gblReturn.ID && OptionID = ThisItem.ID))"
    picked = "!IsBlank(LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = gblMe.ID && OptionID = ThisItem.ID))"
    vote = Lit("""With(
    {mine: LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = gblMe.ID)},
    If(
        IsBlank(mine),
            Collect(colResponses, Patch(Responses, Defaults(Responses), {Title: gblMe.Title, ReturnID: gblReturn.ID, MemberID: gblMe.ID, OptionID: ThisItem.ID})),
        mine.OptionID = ThisItem.ID,
            Remove(Responses, LookUp(Responses, ID = mine.ID));
            Remove(colResponses, mine),
        Patch(colResponses, mine, Patch(Responses, LookUp(Responses, ID = mine.ID), {OptionID: ThisItem.ID, RecordedByID: Blank()}))
    )
)""")
    option_tpl = [
        box(f"{p}conOpt", [
            # bar behind the label shows the share of the company that picked this option
            rect(f"{p}rctOptFill", f"If({picked}, clrTint2, ColorValue(\"#EEF1E7\"))",
                 X=0, Y=0, Height="Parent.Height", Width=f"Parent.Width * {opt_count} / Max(1, {STRENGTH})"),
            lbl(f"{p}lblOptName", f"If({picked}, \"◉  \", \"○  \") & ThisItem.Title", size=10.5,
                X=12, Y=0, Height="Parent.Height", Width="Parent.Width - 64", Wrap=False, VerticalAlign="VerticalAlign.Middle"),
            lbl(f"{p}lblOptCount", opt_count, size=10.5, weight="FontWeight.Bold", color="clrStrong", Align="Align.Right",
                X="Parent.Width - 52", Y=0, Width=40, Height="Parent.Height", VerticalAlign="VerticalAlign.Middle"),
            btn(f"{p}btnOpt", q(""), vote, fill="Color.Transparent", border=f"If({picked}, clrArmy, clrLine2)",
                X=0, Y=0, Width="Parent.Width", Height="Parent.Height", BorderThickness=f"If({picked}, 2, 1)",
                DisplayMode=f"If({closed}, DisplayMode.View, DisplayMode.Edit)",
                AccessibleLabel=f"ThisItem.Title & \", \" & {opt_count} & \" answers\" & If({picked}, \", your answer\", \"\")",
                HoverFill="RGBA(28, 63, 43, 0.05)", PressedFill="RGBA(28, 63, 43, 0.1)"),
        ], X=0, Y=4, Width="Parent.TemplateWidth", Height=46, **radius(10), LayoutDirection=None, LayoutGap=None,
            LayoutAlignItems=None),
    ]
    # conOpt uses manual layout so the fill bar can sit behind the text
    option_tpl[0]["chatConOpt"]["Variant"] = "ManualLayout"
    for k in ("LayoutDirection", "LayoutGap", "LayoutAlignItems", "PaddingTop", "PaddingRight", "PaddingBottom", "PaddingLeft"):
        option_tpl[0]["chatConOpt"]["Properties"].pop(k, None)

    answered = ANSWERED.format(r=r)
    return card(f"{p}conCard", [
        box(f"{p}conCardTop", [
            tag(f"{p}lblCardTag", f"If({closed}, \"LOCKED\", Upper(gblReturn.Kind.Value))", locked=closed),
            lbl(f"{p}lblCardDue", f"If({closed}, \"Locked\", \"Closes \" & Text(gblReturn.ClosesAt, \"ddd d mmm, hh:mm\") & \" · \" & "
                                 f"DateDiff(Now(), gblReturn.ClosesAt, TimeUnit.Days) & \" d\")",
                size=9, weight="FontWeight.Semibold", color=f"If({URGENT.format(r=r)}, clrWarn, clrMuted)",
                Align="Align.Right", FillPortions=1, Height=20, Wrap=False),
            icon(f"{p}icoCardToggle", "If(gblShowCard, Icon.ChevronUp, Icon.ChevronDown)".replace("Icon.", "Icon."),
                 color="clrMuted", size=32, padding=8, on_select="Set(gblShowCard, !gblShowCard)",
                 tooltip="Show or hide the options", Visible="!nfWide"),
        ], direction="Horizontal", gap=8, Height=32, LayoutAlignItems="LayoutAlignItems.Center"),
        lbl(f"{p}lblCardTitle", "gblReturn.Title", size=12, weight="FontWeight.Bold", Height=42, VerticalAlign="VerticalAlign.Top"),
        lbl(f"{p}lblCardFrom", "\"From \" & gblReturn.Owner & \" · \" & gblReturn.Audience", size=9, color="clrMuted", Height=18, Wrap=False),
        gal(f"{p}galOpts", "Sort(Filter(colOptions, ReturnID = gblReturn.ID), SortOrder)", 54, option_tpl,
            Height="CountRows(Self.AllItems) * 54", Visible="gblShowCard || nfWide"),
        rect(f"{p}rctCardLine", "clrHair", Height=1),
        box(f"{p}conCardFoot", [
            lbl(f"{p}lblCardCount", f"{answered} & \" of \" & {STRENGTH} & \" answered · \" & ({STRENGTH} - {answered}) & \" outstanding\"",
                size=10, color="clrWarn", weight="FontWeight.Semibold", FillPortions=1, Height=40),
            btn(f"{p}btnWhosLeft", f"If({closed}, \"Roll-up →\", \"Who's left →\")",
                f"Set(gblSect, \"All\"); Navigate(If({closed}, scrRollup, scrOutstanding), ScreenTransition.None)",
                fill="Color.Transparent", color="clrArmy", border="Color.Transparent", height=40, Width=120, **pad(0, 0)),
        ], direction="Horizontal", Height=40, LayoutAlignItems="LayoutAlignItems.Center"),
    ], gap=6, Visible="!IsBlank(gblReturn)", **pad(12, 14, 6, 14),
        Height="200 + If(gblShowCard || nfWide, CountRows(Filter(colOptions, ReturnID = gblReturn.ID)) * 54 + 6, 0)")


# ---------------------------------------------------------------- screens
def scr_chat():
    p = "chat"
    send = Lit("""If(
    !IsBlank(Trim(chatTxtMsg.Text)),
    Collect(colMessages, Patch(ChatMessages, Defaults(ChatMessages), {Title: Trim(chatTxtMsg.Text), ChannelID: gblChannel.ID}));
    Reset(chatTxtMsg)
)""")
    mine = "ThisItem.'Created By'.Email = User().Email"
    msg_tpl = [
        box(f"{p}conMsgRow", [
            # spacer pushes your own messages to the right
            box(f"{p}conMsgPush", [], FillPortions=f"If({mine}, 1, 0)", Width=0),
            box(f"{p}conMsgCol", [
                lbl(f"{p}lblMsgWho", f"If({mine}, \"You\", ThisItem.'Created By'.DisplayName) & \" · \" & Text(ThisItem.Created, \"hh:mm\")",
                    size=8, color="clrMuted", Height=16, Wrap=False, Align=f"If({mine}, Align.Right, Align.Left)"),
                # a normal message
                box(f"{p}conMsgBubble", [
                    lbl(f"{p}lblMsgBody", "ThisItem.Title", size=10.5, color=f"If({mine}, Color.White, clrText)",
                        FillPortions=1, VerticalAlign="VerticalAlign.Top", Overflow="Overflow.Scroll"),
                ], fill=f"If({mine}, clrArmy, Color.White)", BorderColor=f"If({mine}, clrArmy, clrLine)", BorderThickness=1,
                    Height=62, **radius(12), **pad(8, 12), Visible="IsBlank(ThisItem.ReturnID)"),
                # a return that was posted into the channel: tap to open it in the card
                btn(f"{p}btnMsgReturn",
                    "\"RETURN  ·  \" & LookUp(colReturns, ID = ThisItem.ReturnID, Title) & \"  →\"",
                    "Set(gblReturn, LookUp(colReturns, ID = ThisItem.ReturnID)); Set(gblShowCard, true)",
                    fill="clrTint", color="clrArmy", border="clrLine2", height=44, r=12, size=9.5,
                    Align="Align.Left", Visible="!IsBlank(ThisItem.ReturnID)"),
            ], gap=2, Width="Min(Parent.Width * 0.8, 520)"),
            box(f"{p}conMsgPull", [], FillPortions=f"If({mine}, 0, 1)", Width=0),
        ], direction="Horizontal", X=0, Y=0, Width="Parent.TemplateWidth", Height="Parent.TemplateHeight", **pad(4, 12)),
    ]
    feed = gal(f"{p}galFeed", "Sort(Filter(colMessages, ChannelID = gblChannel.ID), Created, SortOrder.Ascending)", 92, msg_tpl,
               Default="Last(Self.AllItems)", FillPortions=1, ShowScrollbar=True,
               AccessibleLabel=q("Messages"))
    composer = box(f"{p}conComposer", [
        icon(f"{p}icoNew", "Add", color="clrArmy", size=44, padding=12, tooltip="New return or poll",
             on_select="Set(gblShowNew, true); Navigate(scrReturns, ScreenTransition.None)",
             Fill="clrPage", BorderColor="clrLine2", BorderThickness=1, **radius(22)),
        tin(f"{p}txtMsg", "Message " + "B Coy", FillPortions=1, **radius(22), AccessibleLabel=q("Message")),
        icon(f"{p}icoSend", "Send", color="Color.White", size=44, padding=12, tooltip="Send", on_select=send,
             Fill="clrArmy", **radius(22)),
    ], direction="Horizontal", gap=8, fill="White", Height=60, LayoutAlignItems="LayoutAlignItems.Center", **pad(8, 10))
    pinned = box(f"{p}conPinned", [
        icon(f"{p}icoPin", "Pin", color="clrWarn", size=20, padding=2),
        lbl(f"{p}lblPinned", "\"Pinned update: \" & gblChannel.Pinned", size=9.5, color="ColorValue(\"#5A3405\")",
            FillPortions=1, Height=40),
    ], direction="Horizontal", gap=8, fill="clrWarnBg", Height=56, LayoutAlignItems="LayoutAlignItems.Center",
        Visible="!IsBlank(gblChannel.Pinned)", **pad(10, 16))
    body = box(f"{p}conBody", [
        # wide: feed on the left, return card in a panel on the right; phone: card on top, feed below
        box(f"{p}conCardPane", [return_card(p)], Height="If(IsBlank(gblReturn), 0, chatConCard.Height + 12)",
            Width="If(nfWide, 380, Parent.Width)", **pad(12, 12, 0, 12)),
        box(f"{p}conFeedPane", [feed, composer], FillPortions=1),
    ], direction="Vertical", FillPortions=1,
        LayoutDirection="If(App.Width >= 1200, LayoutDirection.Horizontal, LayoutDirection.Vertical)")
    root = screen_root(p, "Chat", [
        header(p, "gblChannel.Title", f"{STRENGTH} & \" members · \" & gblChannel.Subtitle"),
        pinned,
        body,
    ])
    return {
        "Properties": {"Fill": f("clrPage"), "OnVisible": f("Set(gblShowCard, true)")},
        "Children": [root],
    }


TEMPLATES = Lit("""Table(
    {Name: "Availability", Kind: "Return", Title: "Availability — ", Options: "Available all weekend" & Char(10) & "Saturday only" & Char(10) & "Sunday only" & Char(10) & "Not available"},
    {Name: "Meal count", Kind: "Return", Title: "Meal count — ", Options: "Eating" & Char(10) & "Not eating"},
    {Name: "Kit sizes", Kind: "Report", Title: "Kit sizes — ", Options: "Submitted"},
    {Name: "Contact check", Kind: "Return", Title: "Contact details check — ", Options: "Details confirmed" & Char(10) & "Details changed"}
)""")


def scr_returns():
    p = "ret"
    tabs = [("todo", "To do"), ("open", "Open"), ("locked", "Locked"), ("mine", "Mine")]
    items = Lit("""Switch(
    gblTab,
    "todo", """ + TODO + """,
    "open", Filter(colReturns As r, !""" + IS_CLOSED.format(r="r") + """),
    "locked", Filter(colReturns As r, """ + IS_CLOSED.format(r="r") + """),
    "mine", Filter(colReturns As r, !IsBlank(""" + MY_RESP.format(r="r") + """))
)""")
    closed = IS_CLOSED.format(r="ThisItem")
    mine = MY_RESP.format(r="ThisItem")
    meta = Lit("""If(
    gblTab = "mine",
        "You answered: " & LookUp(colOptions, ID = """ + mine + """.OptionID, Title),
    """ + closed + """,
        ThisItem.Owner & " · Locked " & Text(Coalesce(ThisItem.LockedAt, ThisItem.ClosesAt), "d mmm"),
    ThisItem.Owner & " · " & ThisItem.Audience & If(ThisItem.Questions > 1, " · " & ThisItem.Questions & " questions", "") &
        If(gblTab = "todo", If(IsBlank(""" + mine + """), " · You haven't answered", " · You owe " & gblMe.Section.Value), "")
)""")
    open_item = Lit("""Set(gblReturn, ThisItem);
Set(gblSect, "All");
If(
    """ + closed + """, Navigate(scrRollup, ScreenTransition.None),
    IsBlank(""" + mine + """), Set(gblShowCard, true); Navigate(scrChat, ScreenTransition.None),
    Navigate(scrOutstanding, ScreenTransition.None)
)""")
    answered = ANSWERED.format(r="ThisItem")
    item_tpl = [
        card(f"{p}conItem", [
            box(f"{p}conItemTop", [
                tag(f"{p}lblItemTag", f"If(gblTab = \"mine\", \"ANSWERED\", {closed}, \"LOCKED\", Upper(ThisItem.Kind.Value))", locked=closed),
                lbl(f"{p}lblItemDue", DUE.format(r="ThisItem"), size=9, weight="FontWeight.Semibold",
                    color=f"If({URGENT.format(r='ThisItem')}, clrWarn, clrMuted)", Align="Align.Right", FillPortions=1,
                    Height=20, Wrap=False),
            ], direction="Horizontal", gap=8, Height=22, LayoutAlignItems="LayoutAlignItems.Center"),
            lbl(f"{p}lblItemTitle", "ThisItem.Title", size=11.5, weight="FontWeight.Bold", Height=40,
                VerticalAlign="VerticalAlign.Top"),
            lbl(f"{p}lblItemMeta", meta, size=9, color="clrMuted", Height=18, Wrap=False),
            box(f"{p}conItemProg", [
                bar(f"{p}conItemBar", f"{answered} / Max(1, {STRENGTH})", locked=closed, FillPortions=1,
                    AlignInContainer="AlignInContainer.Center"),
                lbl(f"{p}lblItemProg", f"{answered} & \" / \" & {STRENGTH}", size=9, weight="FontWeight.Bold",
                    color="clrStrong", Align="Align.Right", Width=56, Height=20),
            ], direction="Horizontal", gap=10, Height=22, LayoutAlignItems="LayoutAlignItems.Center"),
            btn(f"{p}btnItem", q(""), open_item, fill="Color.Transparent", border="Color.Transparent",
                X=0, Y=0, Width="Parent.Width", Height="Parent.Height", AccessibleLabel="ThisItem.Title",
                LayoutMinHeight=0, Visible=True),
        ], gap=4, X=6, Y=6, Width="Parent.TemplateWidth - 12", Height="Parent.TemplateHeight - 12", **pad(12, 14)),
    ]
    # the full-card button needs to sit over the card, outside the auto layout flow
    inner = item_tpl[0]["retConItem"]["Children"]
    overlay_btn = inner.pop()
    item_tpl = [box(f"{p}conItemWrap", [], X=0, Y=0, Width="Parent.TemplateWidth", Height="Parent.TemplateHeight")]
    item_tpl[0]["retConItemWrap"]["Variant"] = "ManualLayout"
    for k in ("LayoutDirection", "LayoutGap", "LayoutAlignItems", "PaddingTop", "PaddingRight", "PaddingBottom", "PaddingLeft"):
        item_tpl[0]["retConItemWrap"]["Properties"].pop(k, None)
    card_ctl = card(f"{p}conItem", inner, gap=4, X=6, Y=6, Width="Parent.Width - 12", Height="Parent.Height - 12", **pad(12, 14))
    btn_props = overlay_btn["retBtnItem"]["Properties"]
    btn_props.pop("LayoutMinHeight", None)
    btn_props["X"], btn_props["Y"] = "=6", "=6"
    btn_props["Width"], btn_props["Height"] = "=Parent.Width - 12", "=Parent.Height - 12"
    item_tpl[0]["retConItemWrap"]["Children"] = [card_ctl, overlay_btn]

    tab_btns = []
    for key, label in tabs:
        text = q(label) if key != "todo" else f"\"To do (\" & CountRows({TODO}) & \")\""
        tab_btns.append(btn(f"{p}btnTab{key.title()}", text, f"Set(gblTab, \"{key}\")", fill="Color.White",
                            color=f"If(gblTab = \"{key}\", clrArmy, clrMuted)", border="Color.White", height=46, r=0,
                            FontWeight=f"If(gblTab = \"{key}\", FontWeight.Bold, FontWeight.Normal)", FillPortions=1,
                            HoverFill="clrHair", PressedFill="clrTint"))
    tab_lines = [rect(f"{p}rctTab{key.title()}", f"If(gblTab = \"{key}\", clrArmy, Color.Transparent)", Height=3, FillPortions=1)
                 for key, _ in tabs]

    tpl_gallery = gal(f"{p}galTemplates", TEMPLATES, 40, [
        btn(f"{p}btnTemplate", "ThisItem.Name",
            "Set(gblNewTpl, ThisItem); Set(gblNewKind, ThisItem.Kind); Set(gblNewDays, 2); Set(gblShowNew, true)",
            fill="RGBA(0, 0, 0, 0.22)", color="Color.White", border="RGBA(212, 221, 183, 0.45)", height=34, r=17, size=9.5,
            X=0, Y=3, Width="Parent.TemplateWidth - 8", HoverColor="Color.White"),
    ], wrap="If(Parent.Width >= 560, 4, 2)", Height=88 if False else "If(Parent.Width >= 560, 40, 80)")

    head = box(f"{p}conHead", [
        box(f"{p}conHeadIn", [
            box(f"{p}conHeadRow", [
                lbl(f"{p}lblTitle", q("Returns"), size=17, color="Color.White", weight="FontWeight.Bold", FillPortions=1, Height=40),
                btn(f"{p}btnNew", q("+  New return"),
                    "Set(gblNewTpl, Blank()); Set(gblNewKind, \"Poll\"); Set(gblNewDays, 2); Set(gblShowNew, true)",
                    fill="clrLight", color="clrDeep", border="clrLight", height=40, r=20, size=10, Width=150,
                    FontWeight="FontWeight.Bold"),
            ], direction="Horizontal", gap=10, Height=44, LayoutAlignItems="LayoutAlignItems.Center"),
            lbl(f"{p}lblTplHint", q("Issue from a template"), size=9, color="clrSoft", Height=22),
            tpl_gallery,
        ], gap=4, Height="100 + retGalTemplates.Height", **pad(14, 16, 12, 16)),
        rect(f"{p}rctRule", "clrMaroon", Height=4),
    ], fill="clrArmy", Height="104 + retGalTemplates.Height")

    tabs_box = box(f"{p}conTabs", [
        box(f"{p}conTabBtns", tab_btns, direction="Horizontal", Height=46),
        box(f"{p}conTabLines", tab_lines, direction="Horizontal", Height=3),
        rect(f"{p}rctTabBase", "clrLine", Height=1),
    ], fill="White", Height=50)

    list_gallery = gal(f"{p}galReturns", items, 150, item_tpl, wrap="If(Parent.Width >= 700, 2, 1)",
                       FillPortions=1, ShowScrollbar=True, AccessibleLabel=q("Returns"))
    empty = lbl(f"{p}lblEmpty", q("Nothing here right now."), size=10.5, color="clrMuted", Align="Align.Center",
                Height=60, Visible=f"CountRows({p}galReturns.AllItems) = 0")

    # New return / poll sheet
    create = Lit("""With(
    {
        opts: Filter(ForAll(Split(retTxtNewOpts.Text, Char(10)), {Value: Trim(ThisRecord.Value)}), !IsBlank(Value)),
        r: Patch(
            Returns, Defaults(Returns),
            {
                Title: Trim(retTxtNewTitle.Text),
                Kind: {Value: gblNewKind},
                Owner: gblMe.Title,
                Audience: "Whole company",
                ClosesAt: DateAdd(DateAdd(Today(), gblNewDays, TimeUnit.Days), 21, TimeUnit.Hours),
                Status: {Value: "Open"},
                ChannelID: gblChannel.ID,
                Questions: 1
            }
        )
    },
    Collect(colReturns, r);
    ForAll(
        Sequence(CountRows(opts)) As i,
        Collect(colOptions, Patch(ReturnOptions, Defaults(ReturnOptions), {Title: Index(opts, i.Value).Value, ReturnID: r.ID, SortOrder: i.Value}))
    );
    Collect(colMessages, Patch(ChatMessages, Defaults(ChatMessages), {Title: "New " & Lower(gblNewKind) & ": " & r.Title, ChannelID: gblChannel.ID, ReturnID: r.ID}));
    Set(gblReturn, r);
    Set(gblShowNew, false);
    Reset(retTxtNewTitle); Reset(retTxtNewOpts);
    Notify("Posted to " & gblChannel.Title, NotificationType.Success);
    Navigate(scrChat, ScreenTransition.None)
)""")
    kinds = [btn(f"{p}btnKind{k}", q(k), f"Set(gblNewKind, \"{k}\")", fill=f"If(gblNewKind = \"{k}\", clrArmy, Color.White)",
                 color=f"If(gblNewKind = \"{k}\", Color.White, clrStrong)", border="clrLine2", height=40, r=20, FillPortions=1,
                 HoverColor=f"If(gblNewKind = \"{k}\", Color.White, clrStrong)", PressedColor="Color.White")
             for k in ("Return", "Poll", "Report")]
    days = [btn(f"{p}btnDays{d}", q(str(d) + " d"), f"Set(gblNewDays, {d})", fill=f"If(gblNewDays = {d}, clrArmy, Color.White)",
                color=f"If(gblNewDays = {d}, Color.White, clrStrong)", border="clrLine2", height=40, r=20, FillPortions=1,
                HoverColor=f"If(gblNewDays = {d}, Color.White, clrStrong)", PressedColor="Color.White")
            for d in (1, 2, 3, 7)]
    sheet = overlay(f"{p}conNew", "gblShowNew", [
        lbl(f"{p}lblNewTitleL", q("Title"), size=9, weight="FontWeight.Bold", color="clrStrong", Height=18),
        tin(f"{p}txtNewTitle", "e.g. Availability — Ex Northern Pine", Default="Coalesce(gblNewTpl.Title, \"\")",
            AccessibleLabel=q("Title")),
        lbl(f"{p}lblNewKindL", q("Type"), size=9, weight="FontWeight.Bold", color="clrStrong", Height=18),
        box(f"{p}conNewKind", kinds, direction="Horizontal", gap=8, Height=40),
        lbl(f"{p}lblNewOptsL", q("Options, one per line"), size=9, weight="FontWeight.Bold", color="clrStrong", Height=18),
        tin(f"{p}txtNewOpts", "Yes\nNo".replace("\n", " / "), Default="Coalesce(gblNewTpl.Options, \"\")",
            Mode="TextMode.MultiLine", Height=110, **pad(10, 14), AccessibleLabel=q("Options, one per line")),
        lbl(f"{p}lblNewDaysL", "\"Closes at 21:00 in · \" & Text(DateAdd(Today(), gblNewDays, TimeUnit.Days), \"ddd d mmm\")",
            size=9, weight="FontWeight.Bold", color="clrStrong", Height=18),
        box(f"{p}conNewDays", days, direction="Horizontal", gap=8, Height=40),
        box(f"{p}conNewActs", [
            btn(f"{p}btnNewCancel", q("Cancel"), "Set(gblShowNew, false)", fill="Color.White", color="clrStrong",
                border="clrLine2", FillPortions=1, HoverColor="clrStrong", PressedColor="clrStrong"),
            btn(f"{p}btnNewPost", q("Post to chat"), create, FillPortions=1,
                DisplayMode="If(IsBlank(Trim(retTxtNewTitle.Text)) || IsBlank(Trim(retTxtNewOpts.Text)), DisplayMode.Disabled, DisplayMode.Edit)",
                DisabledFill="clrLine2", DisabledColor="clrMuted"),
        ], direction="Horizontal", gap=8, Height=44),
    ], "If(IsBlank(gblNewTpl), \"New return or poll\", \"New \" & Lower(gblNewTpl.Name) & \" return\")", 560)

    root = screen_root(p, "Returns", [head, tabs_box, empty, list_gallery])
    return {
        "Properties": {"Fill": f("clrPage")},
        "Children": [root, sheet],
    }


def scr_outstanding():
    p = "out"
    r = "gblReturn"
    left_all = f"CountRows(Filter(colMembers As m, IsBlank(LookUp(colResponses, ReturnID = {r}.ID && MemberID = m.ID))))"
    people = Lit("""Sort(
    Filter(
        colMembers As m,
        (gblSect = "All" || m.Section.Value = gblSect) &&
        IsBlank(LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = m.ID))
    ),
    Section.Value, SortOrder.Ascending
)""")
    person_tpl = [
        card(f"{p}conPerson", [
            box(f"{p}conPersonText", [
                lbl(f"{p}lblPersonName", "ThisItem.Title", size=10.5, weight="FontWeight.Bold", Height=22, Wrap=False),
                lbl(f"{p}lblPersonNote", "ThisItem.Section.Value & \" · \" & ThisItem.Role.Value", size=9, color="clrMuted",
                    Height=18, Wrap=False),
            ], FillPortions=1, LayoutJustifyContent="LayoutJustifyContent.Center"),
            icon(f"{p}icoCall", "Phone", color="clrArmy", size=44, padding=12, tooltip="Call",
                 on_select="Launch(\"tel:\" & ThisItem.Phone)", Fill="clrPage", BorderColor="clrLine2", BorderThickness=1,
                 **radius(22), Visible="!IsBlank(ThisItem.Phone)", AccessibleLabel="\"Call \" & ThisItem.Title"),
            btn(f"{p}btnAnswerFor", q("Answer for"), "Set(gblBehalf, ThisItem)", Width=112,
                AccessibleLabel="\"Answer for \" & ThisItem.Title"),
        ], direction="Horizontal", gap=10, X=0, Y=4, Width="Parent.TemplateWidth", Height=64,
            LayoutAlignItems="LayoutAlignItems.Center", **pad(8, 12)),
    ]
    sects = "Ungroup(Table({V: Table({Value: \"All\"})}, {V: Sort(Distinct(colMembers, Section.Value), Value)}), V)"
    chip_tpl = [
        btn(f"{p}btnChip", "ThisItem.Value", "Set(gblSect, ThisItem.Value)",
            fill="If(gblSect = ThisItem.Value, clrArmy, Color.White)",
            color="If(gblSect = ThisItem.Value, Color.White, clrStrong)", border="If(gblSect = ThisItem.Value, clrArmy, clrLine2)",
            height=36, r=18, size=9.5, X=0, Y=4, Width="Parent.TemplateWidth - 8",
            HoverColor="If(gblSect = ThisItem.Value, Color.White, clrStrong)", PressedColor="Color.White"),
    ]
    remind = Lit("""With(
    {names: Concat(Filter(colMembers As m, IsBlank(LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = m.ID))), Title, ", ")},
    Collect(colMessages, Patch(ChatMessages, Defaults(ChatMessages), {
        Title: "Reminder: " & gblReturn.Title & " closes " & Text(gblReturn.ClosesAt, "ddd d mmm hh:mm") & ". Still to answer: " & names,
        ChannelID: gblReturn.ChannelID,
        ReturnID: gblReturn.ID
    }));
    Notify("Reminder posted in chat", NotificationType.Success)
)""")
    record = Lit("""With(
    {existing: LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = gblBehalf.ID)},
    If(
        IsBlank(existing),
        Collect(colResponses, Patch(Responses, Defaults(Responses), {Title: gblBehalf.Title, ReturnID: gblReturn.ID, MemberID: gblBehalf.ID, OptionID: ThisItem.ID, RecordedByID: gblMe.ID})),
        Patch(colResponses, existing, Patch(Responses, LookUp(Responses, ID = existing.ID), {OptionID: ThisItem.ID, RecordedByID: gblMe.ID}))
    )
);
Notify("Recorded for " & gblBehalf.Title & ": " & ThisItem.Title, NotificationType.Success);
Set(gblBehalf, Blank())""")
    sheet = overlay(f"{p}conBehalf", "!IsBlank(gblBehalf)", [
        lbl(f"{p}lblBehalfNote", q("Recorded as on behalf of them, by you. It shows in the roll-up."), size=9.5,
            color="clrMuted", Height=36),
        gal(f"{p}galBehalf", "Sort(Filter(colOptions, ReturnID = gblReturn.ID), SortOrder)", 52, [
            btn(f"{p}btnBehalfPick", "ThisItem.Title", record, fill="Color.White", color="clrText", border="clrLine2",
                X=0, Y=4, Width="Parent.TemplateWidth", Align="Align.Left", HoverColor="clrText", PressedColor="clrText"),
        ], Height="CountRows(Self.AllItems) * 52"),
        btn(f"{p}btnBehalfCancel", q("Cancel"), "Set(gblBehalf, Blank())", fill="Color.White", color="clrStrong",
            border="clrLine2", HoverColor="clrStrong", PressedColor="clrStrong"),
    ], "\"Answer for \" & gblBehalf.Title", "176 + outGalBehalf.Height")

    summary = box(f"{p}conSummary", [
        box(f"{p}conSumRow", [
            lbl(f"{p}lblLeft", left_all, size=20, weight="FontWeight.Bold", Width=56, Height=40, Wrap=False),
            lbl(f"{p}lblLeftOf", f"\"outstanding of \" & {STRENGTH}", size=10, color="clrMuted", FillPortions=1, Height=40),
            lbl(f"{p}lblLeftDue", DUE.format(r=r), size=9, color="clrWarn", weight="FontWeight.Semibold", Align="Align.Right",
                Width=150, Height=40),
        ], direction="Horizontal", gap=6, Height=40, LayoutAlignItems="LayoutAlignItems.Center"),
        bar(f"{p}conLeftBar", f"({STRENGTH} - {left_all}) / Max(1, {STRENGTH})", height=8),
    ], gap=8, fill="White", Height=84, **pad(14, 16))
    chips = gal(f"{p}galChips", sects, 44, chip_tpl, wrap="If(Parent.Width >= 560, 5, 3)",
                Height="If(Parent.Width >= 560, 44, 88)", AccessibleLabel=q("Filter by section"))
    list_ = gal(f"{p}galPeople", people, 72, person_tpl, FillPortions=1, ShowScrollbar=True, AccessibleLabel=q("Outstanding people"))
    empty = lbl(f"{p}lblEmpty", "\"Everyone in \" & gblSect & \" has answered.\"", size=10.5, color="clrMuted",
                Align="Align.Center", Height=60, Visible=f"CountRows({p}galPeople.AllItems) = 0")
    dock = box(f"{p}conDock", [
        btn(f"{p}btnRemind", q("Send reminder to all outstanding"), remind, fill="Color.White", color="clrArmy", border="clrArmy",
            height=48, r=12, BorderThickness=2, HoverColor="clrArmy", PressedColor="clrArmy",
            DisplayMode=f"If({left_all} = 0, DisplayMode.Disabled, DisplayMode.Edit)"),
    ], fill="White", Height=72, BorderColor="clrLine", **pad(12, 16))
    root = screen_root(p, "Returns", [
        header(p, q("Who's left"), "gblReturn.Title", back="Navigate(scrReturns, ScreenTransition.None)"),
        summary,
        box(f"{p}conList", [chips, empty, list_], gap=4, FillPortions=1, **pad(12, 16, 0, 16)),
        dock,
    ])
    return {"Properties": {"Fill": f("clrPage")}, "Children": [root, sheet]}


def scr_rollup():
    p = "rol"
    r = "gblReturn"
    first = "First(Sort(Filter(colOptions, ReturnID = gblReturn.ID), SortOrder))"
    resp = "Filter(colResponses, ReturnID = gblReturn.ID)"
    first_n = f"CountRows(Filter({resp}, OptionID = {first}.ID))"
    all_n = f"CountRows({resp})"
    none_n = f"({STRENGTH} - {all_n})"
    by_section = Lit("""ForAll(
    Sort(Distinct(colMembers, Section.Value), Value) As s,
    With(
        {
            ms: Filter(colMembers, Section.Value = s.Value),
            rs: Filter(colResponses, ReturnID = gblReturn.ID && LookUp(colMembers, ID = MemberID).Section.Value = s.Value)
        },
        {
            Section: s.Value,
            Picked: CountRows(Filter(rs, OptionID = """ + first + """.ID)),
            Other: CountRows(Filter(rs, OptionID <> """ + first + """.ID)),
            NoAnswer: CountRows(ms) - CountRows(rs),
            Strength: CountRows(ms)
        }
    )
)""")
    names = Lit("""ForAll(
    Filter(colMembers As m, LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = m.ID).OptionID <> """ + first + """.ID) As m,
    With(
        {x: LookUp(colResponses, ReturnID = gblReturn.ID && MemberID = m.ID)},
        {
            Title: m.Title,
            Section: m.Section.Value,
            Answer: If(IsBlank(x), "No answer", LookUp(colOptions, ID = x.OptionID, Title) & If(IsBlank(x.RecordedByID), "", "*"))
        }
    )
)""")
    tsv = Lit("""Copy(
    "Section" & Char(9) & """ + first + """.Title & Char(9) & "Other" & Char(9) & "No answer" & Char(9) & "Strength" & Char(10) &
    Concat(rolGalTable.AllItems, Section & Char(9) & Picked & Char(9) & Other & Char(9) & NoAnswer & Char(9) & Strength, Char(10)) & Char(10) &
    "Total" & Char(9) & Sum(rolGalTable.AllItems, Picked) & Char(9) & Sum(rolGalTable.AllItems, Other) & Char(9) & Sum(rolGalTable.AllItems, NoAnswer) & Char(9) & Sum(rolGalTable.AllItems, Strength)
);
Notify("Table copied. Paste it into Excel or Teams.", NotificationType.Success)""")
    stat = lambda n, value, label, color: card(f"{p}conStat{n}", [
        lbl(f"{p}lblStat{n}", value, size=20, weight="FontWeight.Bold", color=color, Height=36, Wrap=False),
        lbl(f"{p}lblStat{n}L", label, size=9, color="clrMuted", Height=18, Wrap=False),
    ], FillPortions=1, Height=74, **pad(10, 12))
    cell = lambda n, text, w, bold=False: lbl(f"{p}{n}", text, size=10, Width=w, Height=36, Align="Align.Right",
                                               weight="FontWeight.Bold" if bold else "FontWeight.Normal", Wrap=False)
    cols = [("Picked", 64), ("Other", 56), ("NoAnswer", 64), ("Strength", 56)]
    row_tpl = [box(f"{p}conRow", [
        lbl(f"{p}lblRowSect", "ThisItem.Section", size=10, FillPortions=1, Height=36, Wrap=False),
    ] + [cell(f"lblRow{c}", f"ThisItem.{c}", w) for c, w in cols] + [
    ], direction="Horizontal", X=0, Y=0, Width="Parent.TemplateWidth", Height=36,
        LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 6))]
    head_row = box(f"{p}conTHead", [
        lbl(f"{p}lblHSect", q("Section"), size=9, color="clrMuted", weight="FontWeight.Semibold", FillPortions=1, Height=34),
        cell("lblHFirst", f"Left({first}.Title, 8)", 64), cell("lblHOther", q("Other"), 56),
        cell("lblHNone", q("No ans"), 64), cell("lblHStr", q("Str"), 56),
    ], direction="Horizontal", Height=34, LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 6))
    for k in ("lblHFirst", "lblHOther", "lblHNone", "lblHStr"):
        for c in head_row["rolConTHead"]["Children"]:
            key = "rol" + k[0].upper() + k[1:]
            if key in c:
                c[key]["Properties"]["Color"] = "=clrMuted"
                c[key]["Properties"]["Size"] = "=9"
    total_row = box(f"{p}conTTotal", [
        lbl(f"{p}lblTSect", "\"B Coy\"", size=10, weight="FontWeight.Bold", FillPortions=1, Height=36),
    ] + [cell(f"lblT{c}", f"Sum({p}galTable.AllItems, {c})", w, bold=True) for c, w in cols],
        direction="Horizontal", Height=36, LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 6))
    table = box(f"{p}conTable", [
        head_row, rect(f"{p}rctHeadLine", "clrHair", Height=1),
        gal(f"{p}galTable", by_section, 36, row_tpl, Height="CountRows(Self.AllItems) * 36"),
        total_row,
    ], Visible="gblRollView = \"section\"", Height="71 + rolGalTable.Height")
    name_tpl = [box(f"{p}conName", [
        lbl(f"{p}lblName", "ThisItem.Title & \"  ·  \" & ThisItem.Section", size=10, FillPortions=1, Height=38, Wrap=False),
        lbl(f"{p}lblNameAns", "ThisItem.Answer", size=10, weight="FontWeight.Bold",
            color="If(ThisItem.Answer = \"No answer\", clrWarn, clrStrong)", Align="Align.Right", Width=150, Height=38, Wrap=False),
    ], direction="Horizontal", X=0, Y=0, Width="Parent.TemplateWidth", Height=38,
        LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 4))]
    names_g = gal(f"{p}galNames", names, 40, name_tpl, FillPortions=1, ShowScrollbar=True,
                  Visible="gblRollView = \"names\"")
    seg = box(f"{p}conSeg", [
        btn(f"{p}btnSegSection", q("By section"), "Set(gblRollView, \"section\")",
            fill="If(gblRollView = \"section\", Color.White, Color.Transparent)", color="If(gblRollView = \"section\", clrText, clrMuted)",
            border="Color.Transparent", height=38, r=8, size=9.5, FillPortions=1, HoverColor="clrText", PressedColor="clrText"),
        btn(f"{p}btnSegNames", f"\"Not \" & Lower({first}.Title) & \" / no answer\"", "Set(gblRollView, \"names\")",
            fill="If(gblRollView = \"names\", Color.White, Color.Transparent)", color="If(gblRollView = \"names\", clrText, clrMuted)",
            border="Color.Transparent", height=38, r=8, size=9.5, FillPortions=1, HoverColor="clrText", PressedColor="clrText"),
    ], direction="Horizontal", fill="clrLocked", Height=44, **radius(10), **pad(3))
    site = "gblSiteUrl & \"/Lists/Responses/AllItems.aspx?FilterField1=ReturnID&FilterValue1=\" & gblReturn.ID"
    closed = IS_CLOSED.format(r=r)
    lock = Lit("""Patch(colReturns, gblReturn, Patch(Returns, LookUp(Returns, ID = gblReturn.ID), {Status: {Value: "Locked"}, LockedAt: Now()}));
Set(gblReturn, LookUp(colReturns, ID = gblReturn.ID));
Notify("Locked. Answers after this point are not counted.", NotificationType.Information)""")
    root = screen_root(p, "Returns", [
        header(p, "gblReturn.Title", "gblReturn.Owner & \" · \" & gblReturn.Audience", back="Navigate(scrReturns, ScreenTransition.None)"),
        box(f"{p}conLock", [
            icon(f"{p}icoLock", "Lock", color="clrStrong", size=20, padding=2),
            lbl(f"{p}lblLock", f"If(gblReturn.Status.Value = \"Locked\", \"Locked \" & Text(gblReturn.LockedAt, \"ddd d mmm hh:mm\"), "
                               f"{closed}, \"Closed \" & Text(gblReturn.ClosesAt, \"ddd d mmm hh:mm\") & \" · not locked yet\", "
                               f"\"Open · closes \" & Text(gblReturn.ClosesAt, \"ddd d mmm hh:mm\"))",
                size=9.5, color="clrStrong", FillPortions=1, Height=24, Wrap=False),
            btn(f"{p}btnLock", q("Lock now"), lock, fill="Color.White", color="clrStrong", border="clrLine2", height=32, r=16,
                size=9, Width=96, Visible="gblReturn.Status.Value <> \"Locked\" && gblReturn.Owner = gblMe.Title",
                HoverColor="clrStrong", PressedColor="clrStrong"),
        ], direction="Horizontal", gap=8, fill="clrLocked", Height=44, LayoutAlignItems="LayoutAlignItems.Center", **pad(0, 16)),
        box(f"{p}conBody", [
            box(f"{p}conStats", [
                stat("A", first_n, f"{first}.Title", "clrArmy"),
                stat("B", f"{all_n} - {first_n}", q("Other answers"), "clrText"),
                stat("C", none_n, q("No answer"), "clrWarn"),
            ], direction="Horizontal", gap=8, Height=74),
            lbl(f"{p}lblBehalf", f"CountRows(Filter({resp}, !IsBlank(RecordedByID))) & \" answers recorded on behalf by section commanders\"",
                size=9, color="clrMuted", Height=20),
            seg,
            card(f"{p}conPanel", [table, names_g], FillPortions=1, **pad(4, 10)),
        ], gap=10, FillPortions=1, Width="Min(Parent.Width, 820)", AlignInContainer="AlignInContainer.Center", **pad(14, 16, 0, 16)),
        box(f"{p}conDock", [
            btn(f"{p}btnCopy", q("Copy as table"), tsv, height=48, r=12, FillPortions=1),
            btn(f"{p}btnExcel", q("Open in Excel"), f"Launch({site})", fill="Color.White", color="clrArmy", border="clrArmy",
                height=48, r=12, BorderThickness=2, FillPortions=1, HoverColor="clrArmy", PressedColor="clrArmy",
                Tooltip=q("Opens the Responses list in SharePoint, filtered to this return. Use Export > Export to Excel there.")),
        ], direction="Horizontal", gap=8, fill="White", Height=72, **pad(12, 16)),
    ])
    return {"Properties": {"Fill": f("clrPage"), "OnVisible": f("Set(gblRollView, \"section\")")}, "Children": [root]}


def scr_admin():
    p = "adm"
    lists = "gblSiteUrl & \"/Lists/{}\""

    def row(n, title, sub, url, last=False):
        kids = [
            box(f"{p}conRow{n}Text", [
                lbl(f"{p}lblRow{n}", q(title), size=10.5, weight="FontWeight.Bold", Height=22, Wrap=False),
                lbl(f"{p}lblRow{n}Sub", sub, size=9, color="clrMuted", Height=18, Wrap=False),
            ], FillPortions=1, LayoutJustifyContent="LayoutJustifyContent.Center"),
            icon(f"{p}icoRow{n}", "ChevronRight", color="ColorValue(\"#9AA38F\")", size=32, padding=8,
                 on_select=f"Launch({url})", tooltip="Open " + title),
        ]
        out = [box(f"{p}conRow{n}", kids, direction="Horizontal", gap=8, Height=60, LayoutAlignItems="LayoutAlignItems.Center",
                   **pad(0, 8, 0, 14))]
        if not last:
            out.append(rect(f"{p}rctRow{n}", "clrHair", Height=1))
        return out

    comds = "CountRows(Filter(colMembers, Role.Value = \"Section comd\"))"
    admins = "CountRows(Filter(colMembers, Role.Value = \"Admin\"))"
    owners = "CountRows(Distinct(colReturns, Owner))"
    sects = "CountRows(Distinct(colMembers, Section.Value))"
    purge = Lit("""If(
    gblPurgeArmed,
    RemoveIf(ChatMessages, Created < DateAdd(Now(), -90, TimeUnit.Days));
    RemoveIf(colMessages, Created < DateAdd(Now(), -90, TimeUnit.Days));
    Set(gblPurgeArmed, false);
    Notify("Expired chat messages purged", NotificationType.Success),
    Set(gblPurgeArmed, true)
)""")
    expired = "CountRows(Filter(colMessages, Created < DateAdd(Now(), -90, TimeUnit.Days)))"
    sect_h = lambda n, t: lbl(f"{p}lblH{n}", q(t), size=8, weight="FontWeight.Bold", color="clrMuted", Height=24, **pad(8, 4, 0, 4))
    content = box(f"{p}conStack", [
        sect_h("People", "PEOPLE AND STRUCTURE"),
        card(f"{p}conPeople",
             row("Roll", "Nominal roll", f"{STRENGTH} & \" active · Import from Excel in the list\"", lists.format("Members"))
             + row("Sects", "Sections and supervisors", f"{sects} & \" sections · \" & {comds} & \" section comds\"", lists.format("Members"))
             + row("Roles", "Roles", f"{owners} & \" return owners · \" & {comds} & \" section comds · \" & {admins} & \" admins\"",
                   lists.format("Members"), last=True), Height=184),
        sect_h("Content", "CONTENT"),
        card(f"{p}conContent",
             row("Chan", "Channels", "CountRows(colChannels) & \" channels\"", lists.format("Channels"))
             + row("Tpl", "Returns and options", "CountRows(colReturns) & \" returns · \" & CountRows(colOptions) & \" options\"",
                   lists.format("Returns"), last=True), Height=123),
        sect_h("Ret", "RETENTION"),
        card(f"{p}conRetention", [
            box(f"{p}conKv1", [
                lbl(f"{p}lblKv1", q("Chat messages"), size=10, FillPortions=1, Height=24),
                lbl(f"{p}lblKv1V", q("Keep 90 days"), size=10, weight="FontWeight.Bold", Align="Align.Right", Width=160, Height=24),
            ], direction="Horizontal", Height=24),
            box(f"{p}conKv2", [
                lbl(f"{p}lblKv2", q("Closed returns and answers"), size=10, FillPortions=1, Height=24),
                lbl(f"{p}lblKv2V", q("Keep 2 years"), size=10, weight="FontWeight.Bold", Align="Align.Right", Width=160, Height=24),
            ], direction="Horizontal", Height=24),
            box(f"{p}conExpired", [
                lbl(f"{p}lblExpired", f"If({expired} = 0, \"No chat messages past 90 days\", {expired} & \" chat messages are past 90 days\")",
                    size=9.5, color="ColorValue(\"#5A3405\")", FillPortions=1),
            ], fill="clrWarnBg", BorderColor="ColorValue(\"#F0DDB5\")", BorderThickness=1, Height=40, **radius(10), **pad(0, 12)),
            box(f"{p}conPurge", [
                btn(f"{p}btnPurgeCancel", q("Cancel"), "Set(gblPurgeArmed, false)", fill="Color.White", color="clrStrong",
                    border="clrLine2", FillPortions=1, Visible="gblPurgeArmed", HoverColor="clrStrong", PressedColor="clrStrong"),
                btn(f"{p}btnPurge", "If(gblPurgeArmed, \"Tap again to delete\", \"Purge expired\")", purge, fill="clrWarn",
                    border="clrWarn", FillPortions=1, DisplayMode=f"If({expired} = 0, DisplayMode.Disabled, DisplayMode.Edit)",
                    DisabledFill="clrLine2", DisabledColor="clrMuted"),
            ], direction="Horizontal", gap=8, Height=44),
        ], gap=10, Height=186, **pad(12, 14)),
    ], gap=10, FillPortions=1, Width="Min(Parent.Width, 820)", AlignInContainer="AlignInContainer.Center",
        LayoutOverflowY="LayoutOverflow.Scroll", **pad(12))
    root = screen_root(p, "Admin", [
        header(p, q("Admin"), "gblChannel.Title & \" · You are an app admin\"", big=True),
        content,
    ])
    return {"Properties": {"Fill": f("clrPage"), "OnVisible": f("Set(gblPurgeArmed, false)")}, "Children": [root]}


# ---------------------------------------------------------------- App
FORMULAS = Lit("""clrArmy = ColorValue("#1C3F2B");
clrDeep = ColorValue("#12271B");
clrMaroon = ColorValue("#641819");
clrLight = ColorValue("#D4DDB7");
clrSoft = ColorValue("#CFD9C6");
clrPage = ColorValue("#F3F4EF");
clrText = ColorValue("#1B1F1A");
clrMuted = ColorValue("#5C6356");
clrStrong = ColorValue("#3B4136");
clrLine = ColorValue("#E1E4DA");
clrLine2 = ColorValue("#D6DBCB");
clrHair = ColorValue("#EEF0E8");
clrTint = ColorValue("#E6EBDB");
clrTint2 = ColorValue("#D5DEC2");
clrWarn = ColorValue("#8A4B08");
clrWarnBg = ColorValue("#FFF7E6");
clrLocked = ColorValue("#E4E6E1");
clrBadge = ColorValue("#B45309");
nfWide = App.Width >= 900;""")

ONSTART = Lit("""// Site that holds the lists. Used for the Open in Excel and Admin links.
Set(gblSiteUrl, "https://yourtenant.sharepoint.com/sites/ForesterReady");
Concurrent(
    ClearCollect(colMembers, Members),
    ClearCollect(colChannels, Channels),
    ClearCollect(colReturns, Returns),
    ClearCollect(colOptions, ReturnOptions)
);
Set(gblMe, LookUp(colMembers, Lower(Email) = Lower(User().Email)));
Set(gblChannel, First(colChannels));
// Answers: loaded per return, so each query stays delegable (ReturnID = number)
ClearCollect(colResponses, Filter(Responses, ReturnID = -1));
ForAll(colReturns As r, Collect(colResponses, Filter(Responses, ReturnID = r.ID)));
ClearCollect(colMessages, Sort(Filter(ChatMessages, ChannelID = gblChannel.ID), Created, SortOrder.Descending));
// The card in chat shows the open return in this channel that closes soonest
Set(gblReturn, First(Sort(Filter(colReturns, ChannelID = gblChannel.ID && Status.Value = "Open" && ClosesAt > Now()), ClosesAt, SortOrder.Ascending)));
Set(gblTab, "todo");
Set(gblSect, "All");
Set(gblRollView, "section");
Set(gblShowCard, true);
Set(gblShowNew, false);
Set(gblNewKind, "Poll");
Set(gblNewDays, 2);
Set(gblPurgeArmed, false)""")


def main():
    screens = {
        "scrChat": scr_chat(),
        "scrReturns": scr_returns(),
        "scrOutstanding": scr_outstanding(),
        "scrRollup": scr_rollup(),
        "scrAdmin": scr_admin(),
    }
    app = {"App": {"Properties": {"Formulas": f(FORMULAS), "OnStart": f(ONSTART), "StartScreen": f("scrChat")}}}
    src = os.path.join(HERE, "src")
    paste = os.path.join(HERE, "paste")
    os.makedirs(src, exist_ok=True)
    os.makedirs(paste, exist_ok=True)
    banner = "# Generated by powerapp/build.py. Edit build.py and rebuild rather than editing this file.\n"
    with open(os.path.join(src, "App.pa.yaml"), "w") as fh:
        fh.write(banner + dump(app))
    for name, body in screens.items():
        with open(os.path.join(src, name + ".pa.yaml"), "w") as fh:
            fh.write(banner + dump({"Screens": {name: body}}))
        with open(os.path.join(paste, name + ".yaml"), "w") as fh:
            fh.write(dump(body["Children"]))
    print("wrote", ", ".join(screens))


if __name__ == "__main__":
    main()
