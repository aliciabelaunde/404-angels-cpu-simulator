<p align="center">
  <img src="assets/logo.png" alt="404 Angels" width="400">
</p>

# 404 Angels - Quantum computing: theory and hardware

> 🇪🇸 Versión en español: [QUANTUM.md](QUANTUM.md)

Our simulator is a classical computer: an 8-bit CPU where every bit is **0 or 1** and every step is fetch, decode, execute. This document explains what changes when the bit becomes a **qubit**, and how a real quantum computer is built. The practical part is the script [`quantum/bell_state.py`](../quantum/bell_state.py).


## Contents
1. [The qubit and the Bloch sphere](#1-the-qubit-and-the-bloch-sphere)
2. [Superposition and measurement](#2-superposition-and-measurement)
3. [Quantum gates](#3-quantum-gates)
4. [Entanglement and Bell states](#4-entanglement-and-bell-states)
5. [Our script: bell_state.py](#5-our-script-bell_statepy)
6. [Hardware: transmons and trapped ions](#6-hardware-transmons-and-trapped-ions)
7. [Coherence: T1 and T2](#7-coherence-t1-and-t2)
8. [Cryogenics](#8-cryogenics)
9. [Hybrid architecture: CPU + QPU](#9-hybrid-architecture-cpu--qpu)


## 1. The qubit and the Bloch sphere

A classical bit is a switch: 0 or 1. A qubit has two basis states, written $|0\rangle$ and $|1\rangle$, but it can also be in a combination of both:

$$|\psi\rangle = \alpha|0\rangle + \beta|1\rangle \qquad |\alpha|^2 + |\beta|^2 = 1$$

$\alpha$ and $\beta$ are complex numbers called **amplitudes**. $|\alpha|^2$ is the probability of reading 0 and $|\beta|^2$ the probability of reading 1, so they always add up to 1.

The **Bloch sphere** is a way to draw one qubit. Every point on its surface is a possible state:

$$|\psi\rangle = \cos\frac{\theta}{2}|0\rangle + e^{i\varphi}\sin\frac{\theta}{2}|1\rangle$$

- **North pole** ($\theta = 0$): $|0\rangle$.
- **South pole** ($\theta = \pi$): $|1\rangle$.
- **Equator** ($\theta = \pi/2$): 50 % / 50 % superpositions. The angle $\varphi$ (the phase) says where on the equator the state is. For example $|+\rangle = \frac{|0\rangle + |1\rangle}{\sqrt{2}}$ and $|-\rangle = \frac{|0\rangle - |1\rangle}{\sqrt{2}}$ sit on opposite sides.

A gate is a **rotation** of this sphere. That is the easiest way to picture what X, H, S and T do.


## 2. Superposition and measurement

**Superposition** means the qubit really holds both amplitudes at the same time, not that it is secretly 0 or 1 and we don't know which. A coin spinning in the air is a good first picture, though not a perfect one.

Measurement is where the big difference with our CPU shows up. In the simulator we can read AX as many times as we want and it never changes. When a qubit is measured:

1. The result is only 0 or 1, never "both".
2. It comes out 0 with probability $|\alpha|^2$ and 1 with probability $|\beta|^2$.
3. **The superposition is destroyed**. After the measurement the qubit stays in the state that was read.

So one run tells us almost nothing. To estimate the probabilities, the same circuit is prepared and measured many times. Each run is called a **shot**, and our script uses 1024.


## 3. Quantum gates

Gates are the instructions of a quantum computer. Each one is a matrix that multiplies the state vector $\begin{bmatrix}\alpha \\ \beta\end{bmatrix}$. All of them are **reversible**, unlike our ALU, where `AND` loses information.

### X (NOT)

swaps $|0\rangle$ and $|1\rangle$. It is a half turn around the X axis of the sphere.

$$X = \begin{bmatrix} 0 & 1 \\ 1 & 0 \end{bmatrix} \qquad X|0\rangle = |1\rangle$$

### H (Hadamard)

creates superposition. It takes a pole to the equator.

$$H = \frac{1}{\sqrt{2}}\begin{bmatrix} 1 & 1 \\ 1 & -1 \end{bmatrix} \qquad H|0\rangle = \frac{|0\rangle + |1\rangle}{\sqrt{2}} = |+\rangle$$

### S (phase)

a quarter turn around the Z axis. It changes the phase $\varphi$ by $\pi/2$ and leaves the probabilities as they were.

$$S = \begin{bmatrix} 1 & 0 \\ 0 & i \end{bmatrix}$$

### T ($\pi/8$ gate)

an eighth of a turn around Z, so $T^2 = S$.

$$T = \begin{bmatrix} 1 & 0 \\ 0 & e^{i\pi/4} \end{bmatrix}$$

### CNOT (controlled NOT)

works on two qubits, a control and a target. If the control is $|1\rangle$, it applies X to the target. If the control is $|0\rangle$, it does nothing. In the basis $|00\rangle, |01\rangle, |10\rangle, |11\rangle$ (control first):

$$CNOT = \begin{bmatrix} 1 & 0 & 0 & 0 \\ 0 & 1 & 0 & 0 \\ 0 & 0 & 0 & 1 \\ 0 & 0 & 1 & 0 \end{bmatrix}$$

It looks like a conditional jump (`JNZ`) in our ISA, but here the control can be in superposition, and that is what creates entanglement.


## 4. Entanglement and Bell states

Two qubits are **entangled** when their state can't be written as "the state of qubit 0" times "the state of qubit 1". The four Bell states are the simplest examples:

$$|\Phi^+\rangle = \frac{|00\rangle + |11\rangle}{\sqrt{2}} \qquad |\Phi^-\rangle = \frac{|00\rangle - |11\rangle}{\sqrt{2}}$$

$$|\Psi^+\rangle = \frac{|01\rangle + |10\rangle}{\sqrt{2}} \qquad |\Psi^-\rangle = \frac{|01\rangle - |10\rangle}{\sqrt{2}}$$

Our circuit builds $|\Phi^+\rangle$ in two steps:

| Step | Gate | State |
|---|---|---|
| **Start** | | $\lvert 00\rangle$ |
| 1 | H on q0 | $\frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}}$ (q0 in superposition, q1 still 0) |
| 2 | CNOT (q0 → q1) | $\frac{\lvert 00\rangle + \lvert 11\rangle}{\sqrt{2}}$ (q1 copies q0 in each branch) |

Each qubit on its own is still random: 50 % 0, 50 % 1. The two results always match, though. If q0 reads 0, q1 reads 0. If q0 reads 1, q1 reads 1. That is why `01` and `10` **never appear**.


## 5. Our script: bell_state.py

The script is in [`quantum/bell_state.py`](../quantum/bell_state.py) and uses Qiskit 2.6 with the Aer simulator. To run it:

```
cd quantum
pip install -r requirements.txt
python bell_state.py
```

What each part does:

| Lines | Code | What it does |
|---|---|---|
| **Circuit** | `QuantumCircuit(2, 2)` | 2 qubits and 2 classical bits to store the results |
| **Step 1** | `qc.h(0)` | Hadamard on q0: superposition |
| **Step 2** | `qc.cx(0, 1)` | CNOT with q0 as control and q1 as target: entanglement |
| **Step 3** | `qc.barrier()` | Visual line that separates preparing from measuring |
| **Step 4** | `qc.measure([0, 1], [0, 1])` | q0 → bit 0, q1 → bit 1 |
| **Run** | `AerSimulator().run(qc, shots=1024)` | Repeats the circuit 1024 times |
| **Output** | `get_counts()` and `plot_histogram` | How many times each result appeared, as text and as a picture |

The circuit it draws:

![Bell circuit](../quantum/bell_circuit.png)

And the histogram from our run:

![Histogram](../quantum/bell_histogram.png)

| Result | Count | Probability |
|---|---|---|
| 00 | 521 | 50.88 % |
| 01 | 0 | 0 % |
| 10 | 0 | 0 % |
| 11 | 503 | 49.12 % |

Why not exactly 50 / 50? Each shot is random, like flipping a coin 1024 times: you rarely get exactly 512 heads. With more shots the numbers get closer to 50 %. The part that does not change between runs is the zeros in `01` and `10`, which is **the proof of entanglement**.

On a real quantum computer a few `01` and `10` would show up, maybe 1 or 2 %. They come from noise, explained in sections 6 and 7. The Aer simulator is ideal and has no noise.


## 6. Hardware: transmons and trapped ions

A qubit needs a physical system with two levels that we can control and read. The two most used technologies:

| | Superconducting (transmon) | Trapped ions |
|---|---|---|
| **What the qubit is** | A tiny superconducting circuit (a Josephson junction and a capacitor) that behaves like an artificial atom | One charged atom (for example ytterbium) held in place by electric fields |
| **How gates are done** | Microwave pulses | Laser pulses |
| **Gate speed** | Very fast, tens of nanoseconds | Slower, microseconds |
| **Coherence** | Short, around tens to hundreds of microseconds | Long, seconds or more |
| **Connectivity** | Each qubit only talks to its neighbours on the chip | Any ion can interact with any other in the trap |
| **Temperature** | Needs about 10–15 mK | The ions are cooled with lasers, the chamber is in ultra-high vacuum |
| **Who uses it** | IBM, Google | IonQ, Quantinuum |

In short: transmons are fast but forget quickly, ions are slow but remember for much longer. Both have to fight the same problem, decoherence.


## 7. Coherence: T1 and T2

A qubit loses its quantum state because it can't be fully isolated from the environment (heat, vibrations, electromagnetic noise). Two times measure how long it lasts:

- **T1 (relaxation):** how long until $|1\rangle$ decays to $|0\rangle$ by losing energy. It is like a ball at the top of a hill rolling down. If T1 is 100 µs, after about 100 µs most qubits that were in 1 are already in 0.
- **T2 (dephasing):** how long the phase $\varphi$ survives. The qubit may still have the right probabilities, but the relation between $\alpha$ and $\beta$ gets scrambled, and the superposition stops being useful. Always $T_2 \le 2T_1$.

This is why gate speed matters. A program has to finish all its gates before T2 runs out. With 50 ns gates and T2 = 100 µs, a transmon can do around 2000 gates before the state is lost. On real hardware, this is also where the small `01` and `10` counts in our histogram would come from.


## 8. Cryogenics

Transmons only work when they are superconducting, and thermal noise has to be much smaller than the energy of the qubit. At room temperature (about 300 K) the heat alone would flip the qubits all the time.

For that the chip sits inside a dilution refrigerator, the gold "chandelier" in photos of quantum computers. It cools in stages until the bottom plate, where the chip is, reaches about **10–15 mK**. That is colder than outer space (about 2.7 K). The control electronics stay outside, at room temperature, and the microwave pulses travel down through special cables.


## 9. Hybrid architecture: CPU + QPU

A quantum computer does not replace a classical one. The QPU (quantum processing unit) works as a **coprocessor**, the same way a GPU does, and a classical CPU controls it:

```
 CPU (classical)                 QPU (quantum)
 ┌───────────────────┐  circuit  ┌──────────────────┐
 │ Python + Qiskit   │ ────────► │ qubits at 15 mK  │
 │ builds circuit    │           │ runs N shots     │
 │ reads the counts  │ ◄──────── │ measures 0 / 1   │
 └───────────────────┘  counts   └──────────────────┘
```

That is exactly what our script does. Python on a normal computer builds the circuit, sends it to the simulator (or to a real QPU in the cloud), and receives only classical bits: the counts. All the analysis, like the histogram, happens back on the CPU.

How it compares with the Von Neumann machine in our simulator:

| | Von Neumann (our simulator) | QPU |
|---|---|---|
| **Unit of information** | Bit: 0 or 1 | Qubit: superposition of 0 and 1 |
| **Memory** | RAM, caches and virtual memory store data and instructions | No quantum memory to store the program. The circuit is sent each time |
| **Reading data** | Reading a register does not change it | Measuring destroys the superposition |
| **Copying data** | `MOV AX, BX` copies a value | A qubit can't be copied (no-cloning theorem) |
| **Cycle** | Fetch, decode, execute, repeated per instruction | Prepare, apply gates, measure, repeated per shot |
| **Result** | Exact and repeatable | Probabilistic, needs many shots |
| **Operations** | ALU: `ADD`, `AND` (some lose information) | Gates: rotations, all reversible |

So each one is good at different things. The CPU runs the operating system, the loops and the logic. The QPU is useful for specific problems where superposition and entanglement help, like simulating molecules or some optimisation and search algorithms.
