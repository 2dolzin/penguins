import pandas as pd
import seaborn as sns
import matplotlib.pyplot as plt

df = pd.read_csv("penguins.csv")

numeric_cols = ["bill_length_mm", "bill_depth_mm", "flipper_length_mm", "body_mass_g"]
df_clean = df.dropna(subset=numeric_cols + ["species"])

g = sns.pairplot(
    df_clean,
    vars=numeric_cols,
    hue="species",
    diag_kind="kde",
    plot_kws={"alpha": 0.7, "s": 30},
)
g.fig.suptitle("Penguins pairplot by species", y=1.02)

plt.savefig("pairplot.png", dpi=150, bbox_inches="tight")
print(f"Saved pairplot.png ({len(df_clean)} rows after dropping NaN)")
