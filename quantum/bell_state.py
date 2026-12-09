from qiskit import QuantumCircuit
from qiskit_aer import AerSimulator
from qiskit.visualization import plot_histogram

# 1. Circuit with 2 qubits and 2 classical bits
qc = QuantumCircuit(2, 2)

# 2. Hadamard on qubit 0: superposition (|0> + |1>)/sqrt(2)
qc.h(0)

# 3. CNOT (control q0, target q1): entangles the two qubits
qc.cx(0, 1)

# 4. Barrier: separates the preparation from the measurement
qc.barrier()

# 5. Measure both qubits into the classical bits
qc.measure([0, 1], [0, 1])

# 6. Show and save the circuit
print(qc.draw(output="text"))
qc.draw(output="mpl").savefig("bell_circuit.png")

# 7. Run 1024 shots on the Aer simulator
shots = 1024
counts = AerSimulator().run(qc, shots=shots).result().get_counts()

# 8. Print the counts and the probability of each state
print("Counts:", counts)
for state in ["00", "01", "10", "11"]:
    n = counts.get(state, 0)
    print(f"P({state}) = {n / shots * 100:.2f}%")

# 9. Save the histogram
plot_histogram(counts).savefig("bell_histogram.png")