# Preset B3 — Kubernetes Operator (Go / Kubebuilder)

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.
> Scaffolding tool: [Kubebuilder v4](https://book.kubebuilder.io) — upstream Kubernetes SIG project.
> [Operator SDK](https://sdk.operatorframework.io) is a compatible alternative (wraps Kubebuilder, adds OLM/Helm/Ansible support).

---

### Code conventions

#### Reconciler
- One controller per Custom Resource — one `Reconcile()` method, one responsibility
- Reconciliation **must be idempotent** — running twice on the same object must produce the same result
- Never `panic` in a controller — return `(ctrl.Result{}, err)` to trigger a retry
- Use `errors.IsNotFound(err)` to detect deleted resources — do not treat it as an error
- Requeue with backoff: `ctrl.Result{RequeueAfter: time.Minute}` for periodic checks; `ctrl.Result{}` when done
- **Fetch → Diff → Patch** pattern: always re-fetch the object before mutating, never modify stale state
- Separate spec reconciliation from status updates — patch status with `r.Status().Patch()`

#### CRD design
- All API types in `api/<version>/` — one file per Kind
- Use `+kubebuilder:` markers for validation, defaulting, and RBAC — never write CRD YAML by hand
- Status uses `metav1.Condition` slice — never free-form string fields for state
- Mandatory status conditions: `Ready`, `Reconciling`, `Degraded`
- `ObservedGeneration` on status to detect spec drift
- Spec fields are immutable after creation unless explicitly marked `+kubebuilder:validation:XValidation`
- Use `*int32` / `*bool` for optional fields with defaults — distinguish "not set" from zero value

#### Ownership and lifecycle
- Set `OwnerReference` on all child resources — Kubernetes GC handles cleanup automatically
- Use **finalizers** only when external resources need cleanup (cloud resources, external APIs)
- Finalizer name format: `<group>/<short-name>.finalizer` (e.g. `cache.example.com/memcached.finalizer`)
- Remove the finalizer in the same reconcile loop that performs cleanup

#### Error handling (extends A3)
- Wrap errors with context: `fmt.Errorf("reconciling Deployment: %w", err)`
- Transient errors (network, API server): return error → controller-runtime handles backoff
- Terminal errors (invalid config, programming error): update status condition, return `nil` to stop retrying
- Never swallow errors silently — at minimum log and update status

#### Logging
- Use `logr` via `log.FromContext(ctx)` — never `fmt.Println` or `log` standard library
- Always include: `"namespace"`, `"name"`, `"kind"` in log entries
- Log reconcile start/end and each significant action at `Info` level
- Log unexpected states at `Error` level with the full error

### Tests

- Framework: Ginkgo v2 + Gomega + `envtest` (real Kubernetes API server, no mocks)
- `envtest` binary path managed via `setup-envtest` tool
- One `*_controller_test.go` per controller — mirrors the controller file
- Test each reconciliation path: create → reconcile → assert status, create children → update → delete with finalizer
- Use `Eventually` + `Consistently` from Gomega — never `time.Sleep` in tests
- Minimum coverage: 80% on controller logic
- Naming pattern: `[Kind]_[Scenario]_[ExpectedResult]`

```go
// Typical test structure
var _ = Describe("Memcached controller", func() {
    Context("When creating a Memcached resource", func() {
        It("Should create a Deployment with the correct replicas", func() {
            // ...
            Eventually(func() int32 {
                // fetch and assert
            }, timeout, interval).Should(Equal(expectedReplicas))
        })
    })
})
```

### Lint & Quality

- `golangci-lint` with `.golangci.yml` — same linters as Go preset plus:
  - `exhaustive` — exhaustive switch on enums
  - `wrapcheck` — enforce error wrapping at package boundaries
- `controller-gen` markers must be valid — `make manifests` must succeed with zero errors
- `go vet ./...` — zero warnings
- Zero `golangci-lint` warnings in CI

### Commands (B4)

```bash
# ── One-time setup ─────────────────────────────────────────────────────────
# Install Kubebuilder
curl -L -o kubebuilder "https://go.kubebuilder.io/dl/latest/$(go env GOOS)/$(go env GOARCH)"
chmod +x kubebuilder && mv kubebuilder /usr/local/bin/

# Install code-generation tools
go install sigs.k8s.io/controller-tools/cmd/controller-gen@latest
go install sigs.k8s.io/controller-runtime/tools/setup-envtest@latest

# ── Daily commands ──────────────────────────────────────────────────────────
# Install dependencies
go mod download

# Generate CRD manifests and RBAC from +kubebuilder: markers
make manifests

# Generate DeepCopy / runtime.Object implementations
make generate

# Test (spins up a real API server via envtest)
make test

# Lint
golangci-lint run ./...
go vet ./...

# Build operator binary
make build

# Run locally against current kubeconfig context (installs CRDs first)
make install    # installs CRDs into the cluster
make run        # go run ./cmd/main.go

# Build and push Docker image
make docker-build docker-push IMG=<registry>/<image>:<tag>

# Deploy to cluster (kustomize)
make deploy IMG=<registry>/<image>:<tag>

# Teardown
make undeploy
make uninstall  # removes CRDs
```

### Typical structure (Kubebuilder scaffold)

```
api/
└── v1alpha1/
    ├── groupversion_info.go        # GroupVersion + SchemeBuilder
    ├── <kind>_types.go             # Spec, Status, +kubebuilder: markers
    └── zz_generated.deepcopy.go   # auto-generated — do not edit
cmd/
└── main.go                         # Manager setup, controller registration
config/
├── crd/                            # Generated CRD YAML (make manifests)
├── rbac/                           # ClusterRole, RoleBinding from markers
├── manager/                        # Deployment + ServiceAccount for the operator
├── default/                        # Kustomize base (patches all above)
├── samples/                        # Example CR instances for testing
└── prometheus/                     # ServiceMonitor for Prometheus scraping
internal/
└── controller/
    ├── <kind>_controller.go        # Reconciler struct + Reconcile()
    └── <kind>_controller_test.go   # envtest-based integration tests
Dockerfile                          # Multi-stage build (builder + distroless)
Makefile                            # Standard Kubebuilder Makefile
```

### API types baseline

```go
// api/v1alpha1/<kind>_types.go

// +kubebuilder:object:root=true
// +kubebuilder:subresource:status
// +kubebuilder:printcolumn:name="Ready",type="string",JSONPath=".status.conditions[?(@.type==\"Ready\")].status"
// +kubebuilder:printcolumn:name="Age",type="date",JSONPath=".metadata.creationTimestamp"
type MyKind struct {
    metav1.TypeMeta   `json:",inline"`
    metav1.ObjectMeta `json:"metadata,omitempty"`

    Spec   MyKindSpec   `json:"spec,omitempty"`
    Status MyKindStatus `json:"status,omitempty"`
}

type MyKindSpec struct {
    // +kubebuilder:validation:Minimum=1
    // +kubebuilder:validation:Maximum=10
    // +kubebuilder:default=1
    Replicas *int32 `json:"replicas,omitempty"`
}

type MyKindStatus struct {
    // +patchMergeKey=type
    // +patchStrategy=merge
    // +listType=map
    // +listMapKey=type
    Conditions         []metav1.Condition `json:"conditions,omitempty"`
    ObservedGeneration int64              `json:"observedGeneration,omitempty"`
}
```

### Reconciler baseline

```go
// internal/controller/<kind>_controller.go

type MyKindReconciler struct {
    client.Client
    Scheme *runtime.Scheme
}

// +kubebuilder:rbac:groups=<group>,resources=mykinds,verbs=get;list;watch;create;update;patch;delete
// +kubebuilder:rbac:groups=<group>,resources=mykinds/status,verbs=get;update;patch
// +kubebuilder:rbac:groups=<group>,resources=mykinds/finalizers,verbs=update
// +kubebuilder:rbac:groups=apps,resources=deployments,verbs=get;list;watch;create;update;patch;delete

func (r *MyKindReconciler) Reconcile(ctx context.Context, req ctrl.Request) (ctrl.Result, error) {
    log := log.FromContext(ctx)

    obj := &mygroupv1alpha1.MyKind{}
    if err := r.Get(ctx, req.NamespacedName, obj); err != nil {
        return ctrl.Result{}, client.IgnoreNotFound(err)
    }

    // Handle deletion via finalizer
    if !obj.DeletionTimestamp.IsZero() {
        return r.reconcileDelete(ctx, obj)
    }

    // Reconcile desired state
    if err := r.reconcileDeployment(ctx, obj); err != nil {
        meta.SetStatusCondition(&obj.Status.Conditions, metav1.Condition{
            Type:    "Ready",
            Status:  metav1.ConditionFalse,
            Reason:  "ReconcileError",
            Message: err.Error(),
        })
        _ = r.Status().Update(ctx, obj)
        return ctrl.Result{}, err
    }

    meta.SetStatusCondition(&obj.Status.Conditions, metav1.Condition{
        Type:   "Ready",
        Status: metav1.ConditionTrue,
        Reason: "Reconciled",
    })
    obj.Status.ObservedGeneration = obj.Generation
    if err := r.Status().Update(ctx, obj); err != nil {
        return ctrl.Result{}, err
    }

    log.Info("Reconciled successfully")
    return ctrl.Result{}, nil
}
```

### .tool-versions (asdf)

```
golang 1.23.4
kubectl 1.31.2
```

```bash
# Install asdf plugins (once)
asdf plugin add golang
asdf plugin add kubectl
asdf install   # reads .tool-versions

# controller-gen and setup-envtest are installed via go install (see Commands above)
```

### Security checklist (operator-specific supplement to A5)

**RBAC**
- [ ] RBAC markers (`+kubebuilder:rbac`) grant only the verbs actually used — no wildcard `*`
- [ ] `make manifests` output reviewed before each deploy
- [ ] Operator ServiceAccount has no `cluster-admin` binding

**CRD validation**
- [ ] All user-provided string fields have `+kubebuilder:validation:Pattern` or enum constraints
- [ ] Numeric fields have `+kubebuilder:validation:Minimum` / `Maximum`
- [ ] Immutable fields declared with `+kubebuilder:validation:XValidation:rule="self == oldSelf"`

**Supply chain**
- [ ] Operator image built from distroless or UBI minimal — no shell in production image
- [ ] Image pinned to digest in the Deployment manifest (`@sha256:…`)
- [ ] `go mod verify` in CI — checksums validated

**Runtime**
- [ ] Leader election enabled (`--leader-elect=true`) for HA deployments
- [ ] `securityContext` on the manager Pod: `runAsNonRoot`, `readOnlyRootFilesystem`, `allowPrivilegeEscalation: false`
- [ ] Resource `limits` and `requests` set on the manager container
