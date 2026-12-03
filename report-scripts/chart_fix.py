"""Keep bar charts readable when a period has only a few months: pad the x-axis so each bar keeps a
normal width instead of stretching across the whole chart (added 21 Nov 2026)."""
from matplotlib.container import BarContainer

MIN_SLOTS = 6


def pad_bars(fig, min_slots=MIN_SLOTS):
    for ax in fig.axes:
        centers = set()
        for c in ax.containers:
            if isinstance(c, BarContainer) and getattr(c, 'orientation', 'vertical') == 'vertical':
                for r in c.patches:
                    centers.add(round(r.get_x() + r.get_width() / 2))
        n = len(centers)
        if 0 < n < min_slots:
            pad = (min_slots - n) / 2
            ax.set_xlim(min(centers) - 0.5 - pad, max(centers) + 0.5 + pad)
    return fig
