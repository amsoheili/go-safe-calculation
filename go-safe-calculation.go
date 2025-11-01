package gosafecalculation

import "fmt"

type supportedTypes interface {
	int | float64 | float32
}

func subtract[T supportedTypes](a, b T) T {
	return a - b
}

func add[T supportedTypes](a, b T) T {
	return a + b
}

func multiply[T supportedTypes](a, b T) T {
	return a * b
}

func divide[T supportedTypes](a, b T) (T, error) {
	if b == 0 {
		return 0, fmt.Errorf("division by zero")
	}
	return a / b, nil
}
