import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split, cross_val_score
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import LogisticRegression
from sklearn.neighbors import KNeighborsClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import accuracy_score, confusion_matrix, classification_report

FEATURES = ["bill_length_mm", "bill_depth_mm", "flipper_length_mm", "body_mass_g"]
TARGET = "species"

df = pd.read_csv("penguins.csv").dropna(subset=FEATURES + [TARGET])
X = df[FEATURES].values
y = df[TARGET].values
print(f"Data: {len(df)} rows, classes: {dict(zip(*np.unique(y, return_counts=True)))}")

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, stratify=y, random_state=42
)

scaler = StandardScaler().fit(X_train)
X_train_s = scaler.transform(X_train)
X_test_s = scaler.transform(X_test)

models = {
    "LogisticRegression": (LogisticRegression(max_iter=1000), True),
    "KNN(k=5)":           (KNeighborsClassifier(n_neighbors=5), True),
    "RandomForest":       (RandomForestClassifier(n_estimators=200, random_state=42), False),
}

results = {}
fig, axes = plt.subplots(1, 3, figsize=(15, 4))
labels = sorted(np.unique(y))

for ax, (name, (model, needs_scale)) in zip(axes, models.items()):
    Xtr, Xte = (X_train_s, X_test_s) if needs_scale else (X_train, X_test)
    model.fit(Xtr, y_train)
    pred = model.predict(Xte)
    acc = accuracy_score(y_test, pred)
    cv = cross_val_score(model, scaler.transform(X) if needs_scale else X, y, cv=5).mean()
    results[name] = (acc, cv)

    cm = confusion_matrix(y_test, pred, labels=labels)
    sns.heatmap(cm, annot=True, fmt="d", cmap="Blues",
                xticklabels=labels, yticklabels=labels, ax=ax, cbar=False)
    ax.set_title(f"{name}\ntest_acc={acc:.3f}  cv5={cv:.3f}")
    ax.set_xlabel("Predicted")
    ax.set_ylabel("Actual")

plt.tight_layout()
plt.savefig("confusion.png", dpi=150, bbox_inches="tight")

print("\n=== Results ===")
for name, (acc, cv) in results.items():
    print(f"  {name:20s}  test_acc={acc:.4f}   5-fold CV={cv:.4f}")

rf = models["RandomForest"][0]
importances = pd.Series(rf.feature_importances_, index=FEATURES).sort_values(ascending=False)
print("\n=== RandomForest feature importance ===")
print(importances.to_string())

print("\n=== Best model classification report ===")
best_name = max(results, key=lambda k: results[k][1])
best_model, needs_scale = models[best_name]
pred = best_model.predict(X_test_s if needs_scale else X_test)
print(f"(best by CV: {best_name})")
print(classification_report(y_test, pred))
