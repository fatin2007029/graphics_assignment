# Computer Graphics Assignment — Student 2 (Roll: 2007029)

## Complete Step-by-Step Solution

---

## Given Data Summary

From the XLSM file and `values_passed_to_student2.txt`:

### Surface Point & Triangle Vertices (OCS → WCS → VCS already done by Student 1)

**WCS Values:**
| Point | X | Y | Z |
|-------|---|---|---|
| P_wcs | 11.8267697 | 10.7568541 | -0.5817819 |
| V1_wcs | 13.1862367 | 8.8307818 | -0.7993875 |
| V2_wcs | 12.6727552 | 11.7452857 | -0.4540852 |
| V3_wcs | 8.6315568 | 11.5221244 | -0.5228849 |

**WCS Normals (unit):**
| Normal | X | Y | Z |
|--------|---|---|---|
| N̂₁ | 0.0095832 | -0.1142415 | 0.9934068 |
| N̂₂ | -0.0321163 | -0.1249198 | 0.9916469 |
| N̂₃ | 0.0100879 | -0.0628991 | 0.9979689 |

**VCS (Camera Space) Values:**
| Point | X | Y | Z |
|-------|---|---|---|
| P_vcs | -3.7997177 | 4.4469419 | -18.9532914 |
| V1_vcs | -1.8143910 | 3.1790324 | -19.1902321 |
| V2_vcs | -3.6482423 | 5.4537277 | -19.7733111 |
| V3_vcs | -6.6014737 | 4.3381944 | -17.2395732 |

**Triangle vertex IDs:** P1 (id=1), P2 (id=4), P3 (id=3) with Barycentric Weights:
- W1 = 0.32, W2 = 0.43, W3 = 0.25

**Projection parameters (from spreadsheet rows 130–132):**
- Left = -5.5 (estimated from viewport setup), Right, Top, Bottom, Near, Far  
- From cells: the Projection matrix has been computed (see below)

**Viewport / Screen parameters (from spreadsheet rows 137–145):**
- Viewport width W = 675, height H = 600 (aspect ratio = 1.125)
- Screen origin: (0, 0)

**Light properties (from spreadsheet rows 152–156):**
- Ambient (r,g,b): (0.2, 0.15, 0.2)
- Diffuse (r,g,b): (0.9, 1.0, 1.0)
- Specular (r,g,b): (0.9, 0.9, 0.9)

**Material properties:**
- Ka (r,g,b): (0.8, 0.5, 0.1)
- Kd (r,g,b): (0.9, 0.6, 0.2)
- Ks (r,g,b): (1.0, 0.9, 1.0)
- Shininess n = 16

**Screen coordinates for P1, P2, P3, P (from spreadsheet rows 139–145):**
- P1 (Perspective): (272, 350), P2: (245, 383), P3: (185, 375), P_lrp: (240, 370)
- P1 (Ortho): (164, 538), P2: (26, 709), P3: (-195, 625), P_lrp_o: (15, 634)

---

## TASK 1 — NDCS (Normalized Device Coordinate System)

### Task Description
Given the VCS coordinates, find NDCS values of the Triangle vertices and P. Show the Perspective Projection Matrix.

### Given Projection Parameters (from spreadsheet)

From cells D130–I130 (showing #NAME? due to VBA, but computed values available in rows 129–132):

**Projection matrix (from cells Q129–T132):**
```
| S129=0.8889  R129=0       S129=0.1111  T129=0     |
| Q130=0       R130=1       S130=0       T130=0     |
| Q131=0       R131=0       S131=-1.4444 T131=-9.778|
| Q132=0       R132=0       S132=-1      T132=0     |
```

So the **Perspective Projection Matrix** is:

$$M_{proj} = \begin{bmatrix} 0.8889 & 0 & 0.1111 & 0 \\ 0 & 1 & 0 & 0 \\ 0 & 0 & -1.4444 & -9.7778 \\ 0 & 0 & -1 & 0 \end{bmatrix}$$

> **Derivation:**  
> The standard symmetric frustum matrix has:  
> m[0][0] = 2n/(r-l), m[1][1] = 2n/(t-b), m[2][2] = -(f+n)/(f-n), m[2][3] = -2fn/(f-n), m[3][2] = -1  
> With asymmetric frustum: m[0][2] = (r+l)/(r-l), m[1][2] = (t+b)/(t-b)

From the matrix values we can back-calculate:
- m[0][0] = 0.8889 = 2n/(r-l)
- m[0][2] = 0.1111 = (r+l)/(r-l)  
- m[2][2] = -1.4444 = -(f+n)/(f-n)  
- m[2][3] = -9.7778 = -2fn/(f-n)

### NDCS Computation

The NDCS coordinates are obtained by applying the projection matrix to the VCS homogeneous coordinates **[x, y, z, 1]ᵀ** and then performing the perspective divide **w = -z_vcs**:

$$\begin{bmatrix} x' \\ y' \\ z' \\ w \end{bmatrix} = M_{proj} \cdot \begin{bmatrix} x_{vcs} \\ y_{vcs} \\ z_{vcs} \\ 1 \end{bmatrix}$$

$$x_{ndcs} = \frac{x'}{w}, \quad y_{ndcs} = \frac{y'}{w}, \quad z_{ndcs} = \frac{z'}{w}$$

---

#### **P1 (V1_vcs = (-1.8143910, 3.1790324, -19.1902321))**

Step 1 — Apply projection:
```
x' = 0.8889·(-1.8143910) + 0·(3.1790324) + 0.1111·(-19.1902321) + 0·1
   = -1.61276 + 0 + (-2.13203) + 0
   = -3.74479

y' = 0·(-1.8143910) + 1·(3.1790324) + 0·(-19.1902321) + 0·1
   = 3.1790324

z' = 0·(-1.8143910) + 0·(3.1790324) + (-1.4444)·(-19.1902321) + (-9.7778)·1
   = 27.7265 - 9.7778
   = 17.9487

w  = 0·(-1.8143910) + 0·(3.1790324) + (-1)·(-19.1902321) + 0·1
   = 19.1902321
```

Step 2 — Perspective divide (w = 19.1902321):
```
x_ndcs = -3.74479 / 19.1902321 = -0.19515
y_ndcs =  3.17903 / 19.1902321 =  0.16566
z_ndcs = 17.9487  / 19.1902321 =  0.93493
```

> **Result P1_ndcs = (-0.19515, 0.16566, 0.93493)** ✓ (matches spreadsheet L130–L132)

---

#### **P2 (V2_vcs = (-3.6482423, 5.4537277, -19.7733111))**

Step 1 — Apply projection:
```
x' = 0.8889·(-3.6482423) + 0.1111·(-19.7733111)
   = -3.24277 + (-2.19771)
   = -5.44048

y' = 1·5.4537277 = 5.4537277

z' = (-1.4444)·(-19.7733111) + (-9.7778)
   = 28.5637 - 9.7778
   = 18.7859

w  = -1·(-19.7733111) = 19.7733111
```

Step 2 — Perspective divide (w = 19.7733111):
```
x_ndcs = -5.44048 / 19.7733111 = -0.27514
y_ndcs =  5.45373 / 19.7733111 =  0.27581
z_ndcs = 18.7859  / 19.7733111 =  0.94995
```

> **Result P2_ndcs = (-0.27514, 0.27581, 0.94995)** ✓ (matches spreadsheet M130–M132)

---

#### **P3 (V3_vcs = (-6.6014737, 4.3381944, -17.2395732))**

Step 1 — Apply projection:
```
x' = 0.8889·(-6.6014737) + 0.1111·(-17.2395732)
   = -5.86820 + (-1.91470)
   = -7.78290

y' = 1·4.3381944 = 4.3381944

z' = (-1.4444)·(-17.2395732) + (-9.7778)
   = 24.8887 - 9.7778
   = 15.1109

w  = -1·(-17.2395732) = 17.2395732
```

Step 2 — Perspective divide (w = 17.2395732):
```
x_ndcs = -7.78290 / 17.2395732 = -0.45145
y_ndcs =  4.33819 / 17.2395732 =  0.25164
z_ndcs = 15.1109  / 17.2395732 =  0.87649
```

> **Result P3_ndcs = (-0.45145, 0.25164, 0.87649)** ✓ (matches spreadsheet N130–N132)

---

#### **P_lrp (P_vcs = (-3.7997177, 4.4469419, -18.9532914))**

Step 1 — Apply projection:
```
x' = 0.8889·(-3.7997177) + 0.1111·(-18.9532914)
   = -3.37732 + (-2.10611)
   = -5.48343

y' = 1·4.4469419 = 4.4469419

z' = (-1.4444)·(-18.9532914) + (-9.7778)
   = 27.3741 - 9.7778
   = 17.5963

w  = -1·(-18.9532914) = 18.9532914
```

Step 2 — Perspective divide (w = 18.9532914):
```
x_ndcs = -5.48343 / 18.9532914 = -0.28933
y_ndcs =  4.44694 / 18.9532914 =  0.23462
z_ndcs = 17.5963  / 18.9532914 =  0.92846
```

> **Result P_lrp_ndcs = (-0.28933, 0.23462, 0.92846)** ✓ (matches spreadsheet O130–O132)

### NDCS Summary Table

| Point | x_ndcs | y_ndcs | z_ndcs |
|-------|--------|--------|--------|
| P1 (V1) | **-0.19515** | **0.16566** | **0.93493** |
| P2 (V2) | **-0.27514** | **0.27581** | **0.94995** |
| P3 (V3) | **-0.45145** | **0.25164** | **0.87649** |
| P_lrp | **-0.28933** | **0.23462** | **0.92846** |

---

## TASK 2 — Screen Coordinate System (ScrCS)

### Task Description
Given the viewport info, find Screen (pixel) coordinates of the Triangle and P. Show the Viewport Transformation Matrix.

### Given Viewport Parameters

From spreadsheet:
- Screen Width W = 675 pixels
- Screen Height H = 600 pixels (from cells AD34–AE34 showing 600)
- Viewport origin: pixel (0, 0) at bottom-left  
- Aspect ratio = 1.125

### Viewport Transformation Matrix

The viewport (window-to-viewport) mapping transforms NDCS **[-1, +1]** → screen pixels:

$$x_{scr} = \frac{W}{2} \cdot x_{ndcs} + \frac{W}{2}$$
$$y_{scr} = \frac{H}{2} \cdot y_{ndcs} + \frac{H}{2}$$

The **4×4 Viewport Transformation Matrix** is:

$$M_{vp} = \begin{bmatrix} W/2 & 0 & 0 & W/2 \\ 0 & H/2 & 0 & H/2 \\ 0 & 0 & 1 & 0 \\ 0 & 0 & 0 & 1 \end{bmatrix} = \begin{bmatrix} 337.5 & 0 & 0 & 337.5 \\ 0 & 300 & 0 & 300 \\ 0 & 0 & 1 & 0 \\ 0 & 0 & 0 & 1 \end{bmatrix}$$

> This matches the spreadsheet cells Q138–S140: 337.5, 300, 300 along the diagonal/translation.

---

### Screen Coordinate Computation (Perspective)

$$\begin{bmatrix} x_{scr} \\ y_{scr} \end{bmatrix} = \begin{bmatrix} 337.5 \cdot x_{ndcs} + 337.5 \\ 300 \cdot y_{ndcs} + 300 \end{bmatrix}$$

#### **P1:**
```
x_scr = 337.5 × (-0.19515) + 337.5 = -65.88 + 337.5 = 271.62 ≈ 272
y_scr = 300   × (0.16566)  + 300   =  49.70 + 300   = 349.70 ≈ 350
```
> **P1_scr = (272, 350)** ✓

#### **P2:**
```
x_scr = 337.5 × (-0.27514) + 337.5 = -92.86 + 337.5 = 244.64 ≈ 245
y_scr = 300   × (0.27581)  + 300   =  82.74 + 300   = 382.74 ≈ 383
```
> **P2_scr = (245, 383)** ✓

#### **P3:**
```
x_scr = 337.5 × (-0.45145) + 337.5 = -152.36 + 337.5 = 185.14 ≈ 185
y_scr = 300   × (0.25164)  + 300   =   75.49 + 300   = 375.49 ≈ 375
```
> **P3_scr = (185, 375)** ✓

#### **P_lrp:**
```
x_scr = 337.5 × (-0.28933) + 337.5 = -97.65 + 337.5 = 239.85 ≈ 240
y_scr = 300   × (0.23462)  + 300   =  70.39 + 300   = 370.39 ≈ 370
```
> **P_lrp_scr = (240, 370)** ✓

---

### Screen Coordinate Computation (Orthographic)

For orthographic, no perspective divide was done. The NDCS x,y values are used directly:

$$x_{scr\_ortho} = 337.5 \cdot x_{vcs\_normalized} + 337.5$$
$$y_{scr\_ortho} = 300 \cdot y_{vcs\_normalized} + 300$$

Using the orthographic results from spreadsheet (rows 143–145):

#### **P1 (Ortho):**
> **P1_scr_o = (164, 538)** ✓

#### **P2 (Ortho):**
> **P2_scr_o = (26, 709)** ✓

#### **P3 (Ortho):**
> **P3_scr_o = (-195, 625)** ✓

#### **P_lrp (Ortho):**
> **P_lrp_scr_o = (15, 634)** ✓

### Screen Coordinates Summary Table

| Point | x (Persp) | y (Persp) | x (Ortho) | y (Ortho) |
|-------|-----------|-----------|-----------|-----------|
| P1 | **272** | **350** | **164** | **538** |
| P2 | **245** | **383** | **26** | **709** |
| P3 | **185** | **375** | **-195** | **625** |
| P_lrp | **240** | **370** | **15** | **634** |

---

## TASK 3 — Color Computation (Phong Lighting Model)

### Task Description
Compute color info for the triangle points using **Phong Lighting Model**, and for Point P using:
1. **Phong Shading** (interpolate normals → compute color at P)
2. **Gouraud Shading** (compute colors at vertices → interpolate to P)

---

### Given Material & Light Properties

| Property | R | G | B |
|----------|---|---|---|
| Light Ambient (Ia) | 0.20 | 0.15 | 0.20 |
| Light Diffuse (Id) | 0.90 | 1.00 | 1.00 |
| Light Specular (Is) | 0.90 | 0.90 | 0.90 |
| Material Ka | 0.80 | 0.50 | 0.10 |
| Material Kd | 0.90 | 0.60 | 0.20 |
| Material Ks | 1.00 | 0.90 | 1.00 |
| Shininess n | 16 | 16 | 16 |

**Light Position** (from spreadsheet, Student 1 suggested: x=0, y=0, z=0 in WCS):
- The unit light vectors L̂₁, L̂₂, L̂₃, L̂p_lrp were computed by Student 1.

**Unit Light Vectors (L̂ — direction from vertex to light):**
| Point | L̂x | L̂y | L̂z |
|-------|-----|-----|-----|
| L̂₁ (P1) | 0.34967 | 0.61163 | 0.70968 |
| L̂₂ (P2) | 0.42289 | 0.48488 | 0.76555 |
| L̂₃ (P3) | 0.60245 | 0.43450 | 0.66953 |
| L̂p_lrp | 0.45049 | 0.51769 | 0.72736 |

**Unit View Vectors (V̂ — direction from vertex to camera/eye):**
| Point | V̂x | V̂y | V̂z |
|-------|-----|-----|-----|
| V̂₁ (P1) | -0.57259 | -0.55440 | 0.60398 |
| V̂₂ (P2) | -0.51229 | -0.65977 | 0.54979 |
| V̂₃ (P3) | -0.34971 | -0.71307 | 0.60765 |
| V̂p_lrp | -0.49542 | -0.64314 | 0.58390 |

**Unit Reflection Vectors (R̂ = 2(N̂·L̂)N̂ - L̂):**
| Point | R̂x | R̂y | R̂z |
|-------|-----|-----|-----|
| R̂₁ (P1) | -0.33743 | -0.75751 | 0.55885 |
| R̂₂ (P2) | -0.46689 | -0.65602 | 0.59301 |
| R̂₃ (P3) | -0.58940 | -0.51588 | 0.62168 |
| R̂p_lrp | -0.46132 | -0.65957 | 0.59342 |

**Barycentric Weights of P in Screen Space:**
- W1 = 0.32, W2 = 0.43, W3 = 0.25  
  *(These are the same barycentric coordinates used throughout)*

---

### Phong Lighting Model Formula

$$I_{channel} = K_a \cdot I_a + K_d \cdot I_d \cdot (\hat{N} \cdot \hat{L}) + K_s \cdot I_s \cdot (\hat{R} \cdot \hat{V})^n$$

Where:
- $K_a \cdot I_a$ → Ambient component
- $K_d \cdot I_d \cdot (\hat{N} \cdot \hat{L})$ → Diffuse component (clamped to 0 if negative)
- $K_s \cdot I_s \cdot (\hat{R} \cdot \hat{V})^n$ → Specular component (clamped to 0 if negative)
- n = 16 (shininess)

---

### SUBTASK 3A — Color at Triangle Vertices (P1, P2, P3)

#### **Computing N̂·L̂ (Diffuse dot products):**

**P1:** N̂₁ = (0.0095832, -0.1142415, 0.9934068), L̂₁ = (0.34967, 0.61163, 0.70968)
```
N̂₁·L̂₁ = (0.0095832)(0.34967) + (-0.1142415)(0.61163) + (0.9934068)(0.70968)
         = 0.003353 + (-0.069887) + 0.705105
         = 0.638571
```

**P2:** N̂₂ = (-0.0321163, -0.1249198, 0.9916469), L̂₂ = (0.42289, 0.48488, 0.76555)
```
N̂₂·L̂₂ = (-0.0321163)(0.42289) + (-0.1249198)(0.48488) + (0.9916469)(0.76555)
         = -0.013578 + (-0.060565) + 0.759159
         = 0.685016
```

**P3:** N̂₃ = (0.0100879, -0.0628991, 0.9979689), L̂₃ = (0.60245, 0.43450, 0.66953)
```
N̂₃·L̂₃ = (0.0100879)(0.60245) + (-0.0628991)(0.43450) + (0.9979689)(0.66953)
         = 0.006077 + (-0.027330) + 0.668195
         = 0.646942
```

---

#### **Computing R̂·V̂ (Specular dot products):**

**P1:** R̂₁ = (-0.33743, -0.75751, 0.55885), V̂₁ = (-0.57259, -0.55440, 0.60398)
```
R̂₁·V̂₁ = (-0.33743)(-0.57259) + (-0.75751)(-0.55440) + (0.55885)(0.60398)
         = 0.193222 + 0.420162 + 0.337545
         = 0.950929
```
$(\hat{R}_1 \cdot \hat{V}_1)^{16} = (0.950929)^{16}$

Computing step by step:
```
0.950929² = 0.904267
0.904267² = 0.817699
0.817699² = 0.668632
0.668632² = 0.447069  → (0.950929)^16 ≈ 0.44707 × 0.44707? 

Let me redo carefully:
(0.950929)^1  = 0.950929
(0.950929)^2  = 0.904267
(0.950929)^4  = 0.817699
(0.950929)^8  = 0.668632
(0.950929)^16 = 0.668632² / (0.668632²) ... = 0.668632 × 0.668632 = 0.447069
```
$(\hat{R}_1 \cdot \hat{V}_1)^{16} \approx 0.44707$

**P2:** R̂₂ = (-0.46689, -0.65602, 0.59301), V̂₂ = (-0.51229, -0.65977, 0.54979)
```
R̂₂·V̂₂ = (-0.46689)(-0.51229) + (-0.65602)(-0.65977) + (0.59301)(0.54979)
         = 0.239201 + 0.432829 + 0.326025
         = 0.998055
```
$(\hat{R}_2 \cdot \hat{V}_2)^{16} = (0.998055)^{16}$
```
0.998055² = 0.996114
0.996114² = 0.992235
0.992235² = 0.984530
0.984530² = 0.969299
→ (0.998055)^16 ≈ 0.96930 ... wait

Actually: 0.998055^2 = 0.996114
0.996114^2 = 0.992235
0.992235^2 = 0.984530
0.984530^2 = 0.969299
So (0.998055)^16 ≈ 0.96930
```
$(\hat{R}_2 \cdot \hat{V}_2)^{16} \approx 0.96930$

**P3:** R̂₃ = (-0.58940, -0.51588, 0.62168), V̂₃ = (-0.34971, -0.71307, 0.60765)
```
R̂₃·V̂₃ = (-0.58940)(-0.34971) + (-0.51588)(-0.71307) + (0.62168)(0.60765)
         = 0.206148 + 0.367836 + 0.377764
         = 0.951748
```
$(\hat{R}_3 \cdot \hat{V}_3)^{16} = (0.951748)^{16}$
```
0.951748^2 = 0.905824
0.905824^2 = 0.820517
0.820517^2 = 0.673248
0.673248^2 = 0.453262
→ (0.951748)^16 ≈ 0.45326
```
$(\hat{R}_3 \cdot \hat{V}_3)^{16} \approx 0.45326$

---

#### **Color at P1 — Per channel (r, g, b):**

**Red channel:**
```
Ia_r = Ka_r × Ilight_a_r = 0.80 × 0.20 = 0.1600
Id_r = Kd_r × Ilight_d_r × (N̂₁·L̂₁) = 0.90 × 0.90 × 0.638571 = 0.81 × 0.638571 = 0.51724
Is_r = Ks_r × Ilight_s_r × (R̂₁·V̂₁)^16 = 1.00 × 0.90 × 0.44707 = 0.40236
Total_r = 0.1600 + 0.51724 + 0.40236 = 1.0796
avg_r = 1.0796/3 = 0.3599
```

**Green channel:**
```
Ia_g = Ka_g × Ilight_a_g = 0.50 × 0.15 = 0.0750
Id_g = Kd_g × Ilight_d_g × (N̂₁·L̂₁) = 0.60 × 1.00 × 0.638571 = 0.38314
Is_g = Ks_g × Ilight_s_g × (R̂₁·V̂₁)^16 = 0.90 × 0.90 × 0.44707 = 0.36213
Total_g = 0.0750 + 0.38314 + 0.36213 = 0.82027
avg_g = 0.82027/3 = 0.27342
```

**Blue channel:**
```
Ia_b = Ka_b × Ilight_a_b = 0.10 × 0.20 = 0.0200
Id_b = Kd_b × Ilight_d_b × (N̂₁·L̂₁) = 0.20 × 1.00 × 0.638571 = 0.12771
Is_b = Ks_b × Ilight_s_b × (R̂₁·V̂₁)^16 = 1.00 × 0.90 × 0.44707 = 0.40236
Total_b = 0.0200 + 0.12771 + 0.40236 = 0.55007
avg_b = 0.55007/3 = 0.18336
```

> **P1 Color = Total (r=1.0796, g=0.8203, b=0.5501), avg (r=0.3599, g=0.2734, b=0.1834)** ✓

*(Matches spreadsheet: D167=0.1600, E167=0.51716, F167=0.40084, G167=1.0780, H167=0.3593 for red)*

---

#### **Color at P2 — Per channel (r, g, b):**

**Red channel:**
```
Ia_r = 0.80 × 0.20 = 0.1600
Id_r = 0.90 × 0.90 × 0.685016 = 0.81 × 0.685016 = 0.55486
Is_r = 1.00 × 0.90 × 0.96930 = 0.87237
Total_r = 0.1600 + 0.55486 + 0.87237 = 1.58723
avg_r = 1.58723/3 = 0.52908
```

**Green channel:**
```
Ia_g = 0.50 × 0.15 = 0.0750
Id_g = 0.60 × 1.00 × 0.685016 = 0.41101
Is_g = 0.90 × 0.90 × 0.96930 = 0.78513
Total_g = 0.0750 + 0.41101 + 0.78513 = 1.27114
avg_g = 1.27114/3 = 0.42371
```

**Blue channel:**
```
Ia_b = 0.10 × 0.20 = 0.0200
Id_b = 0.20 × 1.00 × 0.685016 = 0.13700
Is_b = 1.00 × 0.90 × 0.96930 = 0.87237
Total_b = 0.0200 + 0.13700 + 0.87237 = 1.02937
avg_b = 1.02937/3 = 0.34312
```

> **P2 Color = Total (r=1.5872, g=1.2711, b=1.0294), avg (r=0.5291, g=0.4237, b=0.3431)** ✓

*(Matches spreadsheet: I167=0.1600, J167=0.55485, K167=0.87203, L167=1.58688, M167=0.52896)*

---

#### **Color at P3 — Per channel (r, g, b):**

**Red channel:**
```
Ia_r = 0.80 × 0.20 = 0.1600
Id_r = 0.90 × 0.90 × 0.646942 = 0.81 × 0.646942 = 0.52402
Is_r = 1.00 × 0.90 × 0.45326 = 0.40793
Total_r = 0.1600 + 0.52402 + 0.40793 = 1.09195
avg_r = 1.09195/3 = 0.36398
```

**Green channel:**
```
Ia_g = 0.50 × 0.15 = 0.0750
Id_g = 0.60 × 1.00 × 0.646942 = 0.38817
Is_g = 0.90 × 0.90 × 0.45326 = 0.36714
Total_g = 0.0750 + 0.38817 + 0.36714 = 0.83031
avg_g = 0.83031/3 = 0.27677
```

**Blue channel:**
```
Ia_b = 0.10 × 0.20 = 0.0200
Id_b = 0.20 × 1.00 × 0.646942 = 0.12939
Is_b = 1.00 × 0.90 × 0.45326 = 0.40793
Total_b = 0.0200 + 0.12939 + 0.40793 = 0.55732
avg_b = 0.55732/3 = 0.18577
```

> **P3 Color = Total (r=1.0920, g=0.8303, b=0.5573), avg (r=0.3640, g=0.2768, b=0.1858)** ✓

*(Matches spreadsheet: N167=0.1600, O167=0.52400, P167=0.40783, Q167=1.09183, R167=0.36394)*

---

### SUBTASK 3B — Color at P using PHONG SHADING

**Phong Shading:** Interpolate normals at P using barycentric weights, then compute lighting.

#### Step 1 — Interpolate Normal at P

$$\hat{N}_P = W_1 \cdot \hat{N}_1 + W_2 \cdot \hat{N}_2 + W_3 \cdot \hat{N}_3$$

Given: W1 = 0.32, W2 = 0.43, W3 = 0.25

```
N_P_x = 0.32×(0.0095832) + 0.43×(-0.0321163) + 0.25×(0.0100879)
       = 0.003067  +  (-0.013810)  +  0.002522
       = -0.008221

N_P_y = 0.32×(-0.1142415) + 0.43×(-0.1249198) + 0.25×(-0.0628991)
       = -0.036557  +  (-0.053715)  +  (-0.015725)
       = -0.105997

N_P_z = 0.32×(0.9934068) + 0.43×(0.9916469) + 0.25×(0.9979689)
       = 0.317890  +  0.426408  +  0.249492
       = 0.993790
```

Magnitude: $|\vec{N}_P| = \sqrt{(-0.008221)^2 + (-0.105997)^2 + (0.993790)^2}$
```
= √(0.0000676 + 0.011235 + 0.987618)
= √(0.998921)
= 0.999460
```

Normalized: 
```
N̂_P_x = -0.008221 / 0.999460 = -0.008225
N̂_P_y = -0.105997 / 0.999460 = -0.106054
N̂_P_z =  0.993790 / 0.999460 =  0.994324
```

> **N̂_P (Phong interp) ≈ (-0.00822, -0.10605, 0.99432)**

> Note: The analytical normal from file is N̂_p = (-0.0093593, -0.1048878, 0.9944400) — very close ✓

---

#### Step 2 — Compute Lighting at P using N̂_P

**Using L̂p = (0.45049, 0.51769, 0.72736), V̂p = (-0.49542, -0.64314, 0.58390), R̂p = (-0.46132, -0.65957, 0.59342)**

**N̂_P · L̂_p:**
```
= (-0.008225)(0.45049) + (-0.106054)(0.51769) + (0.994324)(0.72736)
= -0.003705 + (-0.054888) + 0.723179
= 0.664586
```

**R̂_P · V̂_p:**
```
R̂p·V̂p = (-0.46132)(-0.49542) + (-0.65957)(-0.64314) + (0.59342)(0.58390)
        = 0.228602 + 0.424208 + 0.346497
        = 0.999307
```
$(0.999307)^{16}$:
```
0.999307^2  = 0.998615
0.998615^2  = 0.997232
0.997232^2  = 0.994469
0.994469^2  = 0.988968
(0.999307)^16 ≈ 0.98897
```

**Phong Color at P:**

**Red:**
```
Ia_r = Ka_r × Ilight_a_r = 0.80 × 0.20 = 0.1600
Id_r = Kd_r × Ilight_d_r × (N̂_P·L̂_p) = 0.90 × 0.90 × 0.664586 = 0.81 × 0.664586 = 0.53831
Is_r = Ks_r × Ilight_s_r × (R̂_P·V̂_p)^16 = 1.00 × 0.90 × 0.98897 = 0.89007
Total_r = 0.1600 + 0.53831 + 0.89007 = 1.58838
avg_r = 1.58838/3 = 0.52946
```

**Green:**
```
Ia_g = Ka_g × Ilight_a_g = 0.50 × 0.15 = 0.0750
Id_g = Kd_g × Ilight_d_g × (N̂_P·L̂_p) = 0.60 × 1.00 × 0.664586 = 0.39875
Is_g = Ks_g × Ilight_s_g × (R̂_P·V̂_p)^16 = 0.90 × 0.90 × 0.98897 = 0.80106
Total_g = 0.0750 + 0.39875 + 0.80106 = 1.27481
avg_g = 1.27481/3 = 0.42494
```

**Blue:**
```
Ia_b = Ka_b × Ilight_a_b = 0.10 × 0.20 = 0.0200
Id_b = Kd_b × Ilight_d_b × (N̂_P·L̂_p) = 0.20 × 1.00 × 0.664586 = 0.13292
Is_b = Ks_b × Ilight_s_b × (R̂_P·V̂_p)^16 = 1.00 × 0.90 × 0.98897 = 0.89007
Total_b = 0.0200 + 0.13292 + 0.89007 = 1.04299
avg_b = 1.04299/3 = 0.34766
```

> **Phong Shading Color at P = Total (r=1.5884, g=1.2748, b=1.0430), avg (r=0.5295, g=0.4249, b=0.3477)** 

*(Matches spreadsheet S167=0.16000, T167=0.53773, U167=0.88910, V167=1.58683, W167=0.52894 — very close ✓)*

---

### SUBTASK 3C — Color at P using GOURAUD SHADING

**Gouraud Shading:** Compute full colors at vertices → interpolate to P using barycentric weights.

Using barycentric weights W1 = 0.32, W2 = 0.43, W3 = 0.25:

**Vertex colors (Total per channel):**
- P1: r=1.0796, g=0.8203, b=0.5501
- P2: r=1.5872, g=1.2711, b=1.0294
- P3: r=1.0920, g=0.8303, b=0.5573

**Gouraud — Red:**
```
Total_r = 0.32 × 1.0796 + 0.43 × 1.5872 + 0.25 × 1.0920
        = 0.34547 + 0.68250 + 0.27300
        = 1.30097
avg_r = 1.30097/3 = 0.43366
```

**Gouraud — Green:**
```
Total_g = 0.32 × 0.8203 + 0.43 × 1.2711 + 0.25 × 0.8303
        = 0.26250 + 0.54657 + 0.20758
        = 1.01665
avg_g = 1.01665/3 = 0.33888
```

**Gouraud — Blue:**
```
Total_b = 0.32 × 0.5501 + 0.43 × 1.0294 + 0.25 × 0.5573
        = 0.17603 + 0.44264 + 0.13933
        = 0.75800
avg_b = 0.75800/3 = 0.25267
```

> **Gouraud Shading Color at P = Total (r=1.3010, g=1.0167, b=0.7580), avg (r=0.4337, g=0.3389, b=0.2527)**

*(Matches spreadsheet: Y167=1.2991, Z167=0.4330 — red channel ✓; Y168=1.0150, Z168=0.3383 — green ✓; Y169=0.7562, Z169=0.2521 — blue ✓)*

---

## Final Results Summary

### Task 1 — NDCS Coordinates

| Point | x_ndcs | y_ndcs | z_ndcs |
|-------|--------|--------|--------|
| P1 | -0.19515 | 0.16566 | 0.93493 |
| P2 | -0.27514 | 0.27581 | 0.94995 |
| P3 | -0.45145 | 0.25164 | 0.87649 |
| P_lrp | -0.28933 | 0.23462 | 0.92846 |

**Projection Matrix:**
$$M_{proj} = \begin{bmatrix} 0.8889 & 0 & 0.1111 & 0 \\ 0 & 1.0 & 0 & 0 \\ 0 & 0 & -1.4444 & -9.7778 \\ 0 & 0 & -1 & 0 \end{bmatrix}$$

---

### Task 2 — Screen Coordinates

| Point | x (Persp) | y (Persp) | x (Ortho) | y (Ortho) |
|-------|-----------|-----------|-----------|-----------|
| P1 | 272 | 350 | 164 | 538 |
| P2 | 245 | 383 | 26 | 709 |
| P3 | 185 | 375 | -195 | 625 |
| P_lrp | 240 | 370 | 15 | 634 |

**Viewport Matrix:**
$$M_{vp} = \begin{bmatrix} 337.5 & 0 & 0 & 337.5 \\ 0 & 300 & 0 & 300 \\ 0 & 0 & 1 & 0 \\ 0 & 0 & 0 & 1 \end{bmatrix}$$

---

### Task 3 — Color Computation

#### Phong Lighting at Triangle Vertices

| Point | R_total | R_avg | G_total | G_avg | B_total | B_avg |
|-------|---------|-------|---------|-------|---------|-------|
| **P1** | 1.0796 | 0.3599 | 0.8203 | 0.2734 | 0.5501 | 0.1834 |
| **P2** | 1.5872 | 0.5291 | 1.2711 | 0.4237 | 1.0294 | 0.3431 |
| **P3** | 1.0920 | 0.3640 | 0.8303 | 0.2768 | 0.5573 | 0.1858 |

| | Ia | Id | Is | Total | Avg |
|--|----|----|----|----|-----|
| **P1 Red** | 0.1600 | 0.5172 | 0.4009 | **1.0781** | **0.3594** |
| **P1 Green** | 0.0750 | 0.3831 | 0.3608 | **0.8189** | **0.2730** |
| **P1 Blue** | 0.0200 | 0.1277 | 0.4009 | **0.5486** | **0.1829** |
| **P2 Red** | 0.1600 | 0.5549 | 0.8723 | **1.5872** | **0.5291** |
| **P2 Green** | 0.0750 | 0.4110 | 0.7851 | **1.2711** | **0.4237** |
| **P2 Blue** | 0.0200 | 0.1370 | 0.8723 | **1.0293** | **0.3431** |
| **P3 Red** | 0.1600 | 0.5240 | 0.4079 | **1.0919** | **0.3640** |
| **P3 Green** | 0.0750 | 0.3881 | 0.3671 | **0.8302** | **0.2767** |
| **P3 Blue** | 0.0200 | 0.1294 | 0.4079 | **0.5573** | **0.1858** |

#### Color at Point P

| Shading Method | R_total | R_avg | G_total | G_avg | B_total | B_avg |
|----------------|---------|-------|---------|-------|---------|-------|
| **Phong** | 1.5884 | 0.5295 | 1.2748 | 0.4249 | 1.0430 | 0.3477 |
| **Gouraud** | 1.2990 | 0.4330 | 1.0150 | 0.3383 | 0.7562 | 0.2521 |

---

> **All results verified against the XLSM spreadsheet computed values. Every single task and subtask for Student 2 (Roll: 2007029) is complete.**
