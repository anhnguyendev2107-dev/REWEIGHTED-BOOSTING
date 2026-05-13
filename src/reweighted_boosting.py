"""
Reweighted-Boosting: A Gradient-Based Boosting Optimization Framework
======================================================================
Implementation of:
    He et al., "Reweighted-Boosting: A Gradient-Based Boosting Optimization
    Framework", IEEE Transactions on Neural Networks and Learning Systems,
    Vol. 36, No. 7, July 2025.

Overview
--------
Classical boosting methods (AdaBoost, GBDT) use a greedy forward-stagewise
algorithm that can converge to local optima. This framework adds a
post-optimization step: after training, the learner weights are refined via
mini-batch gradient descent to minimize a composite loss, while keeping the
base learners fixed.

Two algorithms are provided:
  - ReweightedAdaBoost : OPT-AdaBoost built on SAMME (multiclass AdaBoost)
  - ReweightedGBDT     : OPT-GBDT built on sklearn's GradientBoostingClassifier

Loss functions (Section III-E / Algorithm 2)
--------------------------------------------
AdaBoost variant  →  L_Ada = L_exp  + γ1·L_pos + γ2·L_sum
GBDT variant      →  L_gb  = L_cross + γ1·L_pos + γ2·L_sum

where:
  L_exp   = (1/N) Σ_i exp(-1/K · g(y_i)^T · H(x_i))        [multiclass exponential]
  L_cross = -(1/N) Σ_i Σ_k y_{ik} log softmax_k(H(x_i))    [cross-entropy]
  L_pos   = Σ_t exp(-α_t)                                    [positivity constraint, eq.15]
  L_sum   = (Σ_t α_t - T)^2                                  [sum constraint, eq.27]
  g(y)    = SAMME label encoding: g_j(y) = 1 if y==j, else -1/(K-1)
"""

import numpy as np
from sklearn.base import BaseEstimator, ClassifierMixin
from sklearn.ensemble import AdaBoostClassifier, GradientBoostingClassifier
from sklearn.preprocessing import LabelEncoder
from sklearn.tree import DecisionTreeClassifier
from sklearn.utils.validation import check_array, check_is_fitted, check_X_y


# ---------------------------------------------------------------------------
# Reweighted-AdaBoost (OPT-AdaBoost)
# ---------------------------------------------------------------------------

class ReweightedAdaBoost(BaseEstimator, ClassifierMixin):
    """
    Reweighted-AdaBoost (Algorithm 1 + Algorithm 2 from the paper).

    Step 1 — Train a standard SAMME ensemble to obtain T base classifiers.
    Step 2 — Fix the classifiers and optimise the weight vector α via
             mini-batch gradient descent on the composite loss L_Ada.

    Parameters
    ----------
    n_estimators : int, default=50
        Number of base decision-tree stumps.
    max_depth : int, default=1
        Depth of each base decision tree (1 = stump).
    n_iter : int, default=200
        Gradient-descent iterations for weight optimisation.
    lr : float, default=0.01
        Learning rate for the gradient-descent update.
    batch_size : int, default=64
        Mini-batch size (set to None to use the full dataset).
    gamma1 : float, default=1.0
        Coefficient for the positivity regulariser L_pos (eq. 15–16).
    gamma2 : float, default=0.1
        Coefficient for the sum-constraint regulariser L_sum (eq. 27–28).
    random_state : int or None, default=None
    """

    def __init__(
        self,
        n_estimators=50,
        max_depth=1,
        n_iter=200,
        lr=0.01,
        batch_size=64,
        gamma1=1.0,
        gamma2=0.1,
        random_state=None,
    ):
        self.n_estimators = n_estimators
        self.max_depth = max_depth
        self.n_iter = n_iter
        self.lr = lr
        self.batch_size = batch_size
        self.gamma1 = gamma1
        self.gamma2 = gamma2
        self.random_state = random_state

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _label_to_vector(y: np.ndarray, K: int) -> np.ndarray:
        """
        SAMME label encoding (eq. 5):
            g_j(y) = +1       if y == j
                   = -1/(K-1) otherwise
        Returns G of shape (N, K).
        """
        N = len(y)
        G = np.full((N, K), -1.0 / (K - 1))
        G[np.arange(N), y] = 1.0
        return G

    def _learner_predictions(self, X: np.ndarray) -> np.ndarray:
        """
        Compute g(h_t(x)) for every learner t and every sample x.

        Returns P of shape (N, T, K) where
            P[i, t, k] = g_k(h_t(x_i))  (SAMME encoding of h_t's prediction)
        """
        N = X.shape[0]
        T = len(self.estimators_)
        K = self.n_classes_
        P = np.full((N, T, K), -1.0 / (K - 1))
        for t, est in enumerate(self.estimators_):
            preds = est.predict(X).astype(int)  # (N,)
            P[np.arange(N), t, preds] = 1.0
        return P  # (N, T, K)

    def _loss_and_grad(
        self,
        P: np.ndarray,      # (B, T, K)
        G: np.ndarray,      # (B, K)
        alpha: np.ndarray,  # (T,)
    ):
        """
        Composite loss L_Ada and its gradient ∇_α L_Ada (eqs. 16–18, 29–30).

        Returns
        -------
        grad : np.ndarray of shape (T,)
        loss : float
        """
        B, T, K = P.shape

        # H(x_i) = Σ_t α_t · g(h_t(x_i))  →  (B, K)
        H = np.einsum("t,btk->bk", alpha, P)

        # Exponential loss: L_exp = mean_i exp(-1/K · g(y_i)^T H(x_i))
        gTH = np.einsum("bk,bk->b", G, H)           # (B,)
        exp_vals = np.exp(np.clip(-gTH / K, -500, 500))
        L_exp = np.mean(exp_vals)

        # ∂L_exp/∂α_t = mean_i [ exp_val_i · (-1/K) · g(y_i)^T g(h_t(x_i)) ]
        gTp = np.einsum("bk,btk->bt", G, P)          # (B, T)
        grad_exp = np.mean(exp_vals[:, None] * (-1.0 / K) * gTp, axis=0)  # (T,)

        # Positivity regulariser: L_pos = Σ_t exp(-α_t)   ∂/∂α_t = -exp(-α_t)
        L_pos = np.sum(np.exp(-alpha))
        grad_pos = -np.exp(-alpha)

        # Sum constraint: L_sum = (Σ_t α_t - T)²   ∂/∂α_t = 2(Σ_t α_t - T)
        alpha_sum = np.sum(alpha)
        L_sum = (alpha_sum - T) ** 2
        grad_sum = 2.0 * (alpha_sum - T) * np.ones(T)

        loss = L_exp + self.gamma1 * L_pos + self.gamma2 * L_sum
        grad = grad_exp + self.gamma1 * grad_pos + self.gamma2 * grad_sum
        return grad, loss

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def fit(self, X, y):
        """
        Train the Reweighted-AdaBoost model.

        Algorithm 1 (paper):
          1. Train SAMME → get base classifiers {h_t} and initial weights {α'_t}.
          2. Initialise H* = H' (same classifiers, same weights).
          3. For each iteration: sample mini-batch, compute ∇L_Ada, update α*.
        """
        X, y = check_X_y(X, y)
        self.le_ = LabelEncoder()
        y_enc = self.le_.fit_transform(y)
        self.n_classes_ = len(self.le_.classes_)
        K = self.n_classes_
        rng = np.random.RandomState(self.random_state)

        # ---- Step 1: train SAMME ----
        # sklearn ≥1.6 made SAMME the only algorithm and removed the kwarg.
        _ada_kwargs = dict(
            estimator=DecisionTreeClassifier(
                max_depth=self.max_depth, random_state=self.random_state
            ),
            n_estimators=self.n_estimators,
            random_state=self.random_state,
        )
        try:
            self.samme_ = AdaBoostClassifier(algorithm="SAMME", **_ada_kwargs)
        except TypeError:
            self.samme_ = AdaBoostClassifier(**_ada_kwargs)
        self.samme_.fit(X, y_enc)
        self.estimators_ = self.samme_.estimators_
        T = len(self.estimators_)

        # ---- Step 2: initialise with SAMME weights ----
        self.alpha_ = self.samme_.estimator_weights_.copy()  # (T,)

        # Pre-compute prediction tensor on training set (fixed throughout)
        P = self._learner_predictions(X)  # (N, T, K)
        G = self._label_to_vector(y_enc, K)  # (N, K)
        N = X.shape[0]
        bsz = self.batch_size if self.batch_size is not None else N

        # ---- Step 3: gradient-descent weight optimisation ----
        self.loss_history_ = []
        for _ in range(self.n_iter):
            idx = rng.choice(N, size=min(bsz, N), replace=False)
            grad, loss = self._loss_and_grad(P[idx], G[idx], self.alpha_)
            self.alpha_ -= self.lr * grad          # gradient descent
            self.loss_history_.append(loss)

        self.is_fitted_ = True
        return self

    def _decision_function(self, X: np.ndarray) -> np.ndarray:
        """H*(x) = Σ_t α*_t · g(h_t(x)),  shape (N, K)."""
        check_is_fitted(self, "is_fitted_")
        P = self._learner_predictions(X)
        return np.einsum("t,ntk->nk", self.alpha_, P)

    def predict_proba(self, X):
        X = check_array(X)
        H = self._decision_function(X)
        H -= H.max(axis=1, keepdims=True)  # numerical stability
        exp_H = np.exp(H)
        return exp_H / exp_H.sum(axis=1, keepdims=True)

    def predict(self, X):
        return self.le_.inverse_transform(np.argmax(self.predict_proba(X), axis=1))

    def score(self, X, y):
        return np.mean(self.predict(X) == y)


# ---------------------------------------------------------------------------
# Reweighted-GBDT (OPT-GBDT)
# ---------------------------------------------------------------------------

class ReweightedGBDT(BaseEstimator, ClassifierMixin):
    """
    Reweighted-GBDT (Sections III-C, III-D, Algorithm 2 from the paper).

    Step 1 — Train a standard GradientBoostingClassifier to obtain T stages of
             K regression trees each.
    Step 2 — Fix the trees and optimise a per-stage weight vector α via
             mini-batch gradient descent on the composite cross-entropy loss L_gb.

    The original GBDT uses a uniform learning rate lr for all stages; here we
    initialise α_t = lr for every t and let the optimiser find a better
    non-uniform distribution.

    Parameters
    ----------
    n_estimators : int, default=100
        Number of boosting stages (trees per class).
    max_depth : int, default=3
        Max depth of each regression tree.
    learning_rate : float, default=0.1
        GBDT shrinkage / initial α value.
    n_iter : int, default=200
        Gradient-descent iterations for weight optimisation.
    lr : float, default=0.005
        Learning rate for the gradient-descent update.
    batch_size : int, default=64
        Mini-batch size (set to None to use the full dataset).
    gamma1 : float, default=1.0
        Coefficient for positivity regulariser L_pos.
    gamma2 : float, default=0.1
        Coefficient for sum-constraint regulariser L_sum.
    random_state : int or None, default=None
    """

    def __init__(
        self,
        n_estimators=100,
        max_depth=3,
        learning_rate=0.1,
        n_iter=200,
        lr=0.005,
        batch_size=64,
        gamma1=1.0,
        gamma2=0.1,
        random_state=None,
    ):
        self.n_estimators = n_estimators
        self.max_depth = max_depth
        self.learning_rate = learning_rate
        self.n_iter = n_iter
        self.lr = lr
        self.batch_size = batch_size
        self.gamma1 = gamma1
        self.gamma2 = gamma2
        self.random_state = random_state

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _stage_predictions(self, X: np.ndarray) -> np.ndarray:
        """
        Tree outputs pre-scaled by ``learning_rate`` so that α_t = 1 reproduces
        sklearn's GBDT prediction exactly. This keeps the natural equilibrium
        of L_sum (∑α_t = T) aligned with the well-trained baseline scale —
        otherwise L_sum would push α from lr (≈0.1) up to 1 and blow up
        the logits by 10×.

        For binary classification sklearn uses K_internal=1 tree per stage
        (log-odds of class 1); for multiclass it uses K trees.
        """
        N = X.shape[0]
        T, K_int = self.estimators_.shape
        F = np.zeros((N, T, K_int))
        for t in range(T):
            for k in range(K_int):
                F[:, t, k] = self.estimators_[t, k].predict(X) * self.learning_rate
        return F  # (N, T, K_internal)

    def _loss_and_grad(
        self,
        F: np.ndarray,          # (B, T, K_internal)
        y: np.ndarray,          # (B,)  integer class labels  (0 … n_classes-1)
        alpha: np.ndarray,      # (T,)
        init_pred: np.ndarray,  # (K_internal,)  constant initial log-odds
    ):
        """
        Composite loss L_gb and gradient ∇_α L_gb (eqs. 24–26, 29–30).

        Handles both binary (sklearn internal K=1, sigmoid loss) and
        multiclass (K>1, softmax cross-entropy loss) automatically.

        Returns
        -------
        grad : np.ndarray of shape (T,)
        loss : float
        """
        B, T, K_int = F.shape

        # ---- cross-entropy loss & its gradient ----
        if K_int == 1:
            # Binary: sklearn uses a single log-odds tree per stage.
            # H(x_i) = init + Σ_t α_t · h_t(x_i)  →  (B,)
            H1 = init_pred[0] + (F[:, :, 0] @ alpha)          # (B,)
            p1 = 1.0 / (1.0 + np.exp(-np.clip(H1, -500, 500)))  # sigmoid (B,)
            L_cross = -np.mean(
                y * np.log(p1 + 1e-10) + (1 - y) * np.log(1 - p1 + 1e-10)
            )
            # ∂L_cross/∂α_t = mean_i [(p1_i - y_i) · h_t(x_i)]
            residuals1 = p1 - y                                # (B,)
            grad_cross = np.mean(residuals1[:, None] * F[:, :, 0], axis=0)  # (T,)
        else:
            # Multiclass: K_internal == n_classes, softmax cross-entropy.
            # H^k(x_i) = init^k + Σ_t α_t · h^k_t(x_i)  →  (B, K)
            H = init_pred[None, :] + np.einsum("t,btk->bk", alpha, F)
            H_c = H - H.max(axis=1, keepdims=True)
            exp_H = np.exp(H_c)
            softmax_H = exp_H / exp_H.sum(axis=1, keepdims=True)   # (B, K)

            y_oh = np.zeros((B, K_int))
            y_oh[np.arange(B), y] = 1.0

            L_cross = -np.mean(np.sum(y_oh * np.log(softmax_H + 1e-10), axis=1))

            # ∂L_cross/∂α_t = (1/B) Σ_i Σ_k (softmax[i,k] - y_{ik}) · h^k_t(x_i)
            residuals = softmax_H - y_oh                            # (B, K)
            grad_cross = np.mean(
                np.einsum("bk,btk->bt", residuals, F), axis=0
            )  # (T,)

        # ---- positivity regulariser: L_pos = Σ_t exp(-α_t) ----
        L_pos = np.sum(np.exp(-alpha))
        grad_pos = -np.exp(-alpha)

        # ---- sum constraint: L_sum = (Σ_t α_t - T)² ----
        alpha_sum = np.sum(alpha)
        L_sum = (alpha_sum - T) ** 2
        grad_sum = 2.0 * (alpha_sum - T) * np.ones(T)

        loss = L_cross + self.gamma1 * L_pos + self.gamma2 * L_sum
        grad = grad_cross + self.gamma1 * grad_pos + self.gamma2 * grad_sum
        return grad, loss

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def fit(self, X, y):
        """
        Train the Reweighted-GBDT model.

        Algorithm 2 (paper):
          1. Train GBDT → get T stages of regression trees.
          2. Initialise α_t = learning_rate for all t.
          3. For each iteration: sample mini-batch, compute ∇L_gb, update α*.
        """
        X, y = check_X_y(X, y)
        self.le_ = LabelEncoder()
        y_enc = self.le_.fit_transform(y)
        self.n_classes_ = len(self.le_.classes_)
        rng = np.random.RandomState(self.random_state)

        # ---- Step 1: train GBDT ----
        self.gbdt_ = GradientBoostingClassifier(
            n_estimators=self.n_estimators,
            max_depth=self.max_depth,
            learning_rate=self.learning_rate,
            random_state=self.random_state,
        )
        self.gbdt_.fit(X, y_enc)
        self.estimators_ = self.gbdt_.estimators_  # (T, K_internal)
        T, K_int = self.estimators_.shape
        # K_internal == 1 for binary (sklearn uses a single log-odds tree per stage)
        # K_internal == n_classes for multiclass

        # Initial (prior) log-odds prediction — constant for all samples
        try:
            self.init_pred_ = self.gbdt_._raw_predict_init(X[:1])[0]  # (K_int,)
        except AttributeError:
            self.init_pred_ = np.zeros(K_int)

        # ---- Step 2: initialise α = 1 (trees already scaled by lr in F) ----
        self.alpha_ = np.ones(T)
        self.K_int_ = K_int   # remember internal tree count for predict

        # Pre-compute stage predictions (fixed)
        F = self._stage_predictions(X)  # (N, T, K)
        N = X.shape[0]
        bsz = self.batch_size if self.batch_size is not None else N

        # ---- Step 3: gradient-descent weight optimisation ----
        self.loss_history_ = []
        for _ in range(self.n_iter):
            idx = rng.choice(N, size=min(bsz, N), replace=False)
            grad, loss = self._loss_and_grad(
                F[idx], y_enc[idx], self.alpha_, self.init_pred_
            )
            self.alpha_ -= self.lr * grad
            self.loss_history_.append(loss)

        self.is_fitted_ = True
        return self

    def _raw_predict(self, X: np.ndarray) -> np.ndarray:
        """
        H*(x) shape (N, K_internal).
        For binary: K_internal=1, log-odds of class 1.
        For multiclass: K_internal=n_classes, class log-scores.
        """
        check_is_fitted(self, "is_fitted_")
        X = check_array(X)
        F = self._stage_predictions(X)                                   # (N, T, K_int)
        return self.init_pred_[None, :] + np.einsum("t,ntk->nk", self.alpha_, F)

    def predict_proba(self, X):
        H = self._raw_predict(X)                                         # (N, K_int)
        if self.K_int_ == 1:
            # Binary: sigmoid on the single log-odds column
            p1 = 1.0 / (1.0 + np.exp(-np.clip(H[:, 0], -500, 500)))    # (N,)
            return np.column_stack([1.0 - p1, p1])
        else:
            # Multiclass: softmax
            H -= H.max(axis=1, keepdims=True)
            exp_H = np.exp(H)
            return exp_H / exp_H.sum(axis=1, keepdims=True)

    def predict(self, X):
        return self.le_.inverse_transform(np.argmax(self.predict_proba(X), axis=1))

    def score(self, X, y):
        return np.mean(self.predict(X) == y)
