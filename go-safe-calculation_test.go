package gosafecalculation

import "testing"

func TestSubtract(t *testing.T) {
	operand1 := 2.3
	operand2 := 1.0
	result := subtract(operand1, operand2)

	var correctResult float64 = operand1 - operand2
	if result != correctResult {
		t.Fatalf("subtract result was supposed to be %v but got %v", correctResult, result)
	}
}

func TestAdd(t *testing.T) {
	operand1 := 2.3
	operand2 := 1.0
	result := add(operand1, operand2)

	var correctResult float64 = operand1 + operand2
	if result != correctResult {
		t.Fatalf("addition result was supposed to be %v but got %v", correctResult, result)
	}
}

func TestMultiply(t *testing.T) {
	operand1 := 2.3
	operand2 := 2.0
	result := multiply(operand1, operand2)

	var correctResult float64 = operand1 * operand2
	if result != correctResult {
		t.Fatalf("multiply result was supposed to be %v but got %v", correctResult, result)
	}
}

func TestDivide(t *testing.T) {
	operand1 := 2.3
	operand2 := 0.0
	result, error := divide(operand1, operand2)

	if error != nil {
		t.Fatalf("Division was not done, maybe it was divide by zero!!")
	}

	var correctResult float64 = operand1 / operand2

	if result != correctResult {
		t.Fatalf("Division result was supposed to be %v but got %v", correctResult, result)
	}
}
